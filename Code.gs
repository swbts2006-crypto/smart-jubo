/**
 * 스마트 주보 - 구글 시트 통합 데이터 연동 엔진 스크립트
 * 처리 대상: 접속 로그, 마음으로 드리는 고백 제출, 목장 나눔, 심방 및 양육 자율 신청서, 성경 통독 체크
 */

function doPost(e) {
  // 주보 게시(관리자): 본문이 JSON 글(text/plain)로 옵니다. 기존 시트 전송은 그대로 아래로 갑니다.
  if (e && e.postData && e.postData.contents && String(e.postData.type || '').indexOf('text/plain') === 0) {
    var pubBody = null;
    try { pubBody = JSON.parse(e.postData.contents); } catch (err) { pubBody = null; }
    if (pubBody && pubBody.action === 'donationReceipt') return receiptSubmit_(pubBody);   // 기부금 영수증 신청
    if (pubBody && pubBody.action) return publishApi_(pubBody);
  }
  if (e && e.parameter && e.parameter.type === '특별기록') return saveSpecialRecord_(e);
  if (e && e.parameter && e.parameter.type === 'reading') return saveReading_(e);   // 성경 통독 체크
  // CORS 처리 헤더 구성
  var output = ContentService.createTextOutput();
  
  try {
    var param = e.parameter;
    var type = param.type; // 데이터 전송 구분을 위한 식별 키
    
    // 현재 활성화된 구글 스프레드시트 가져오기
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = "";
    var headers = [];
    var rowData = [];
    
    // 1. 요청 타입별 적치할 시트 이름 및 헤더 필드 매핑 구조 분기
    if (type === "접속자") {
      sheetName = "1_접속자로그";
      headers = ["기록일시", "주보설정날짜", "활동내용"];
      rowData = [param.date, param.bulletinDate, param.content];
      
    } else if (type === "마드고") {
      sheetName = "2_마음의고백";
      headers = ["제출일시", "작성자", "성경본문", "설교제목", "받은은혜와 깨달음", "기도제목"];
      rowData = [param.date, param.author, param.biblePassage, param.sermonTitle, param.grace, param.prayer];
      
    } else if (type === "목장나눔") {
      sheetName = "3_목장나눔기록";
      headers = ["작성일자", "소속목장", "작성성도", "나눔내용", "공유범위"];
      rowData = [param.date, param.mokjang, param.author, param.text, param.공유여부];
      
    } else if (type === "심방양육신청") {
      sheetName = "4_심방양육신청서";
      headers = ["신청일자", "소속목장", "신청성도", "희망일정 및 기입내용", "공유범위"];
      rowData = [param.date, param.mokjang, param.author, param.text, param.공유여부];
    } else {
      return output.setContent(JSON.stringify({status: "SUCCESS", message: "Unknown type bypassed"})).setMimeType(ContentService.MimeType.JSON);
    }
    
    // 2. 대상 시트가 존재하지 않을 경우 자동 생성 및 헤더 배치 인프라 가동
    var targetSheet = ss.getSheetByName(sheetName);
    if (!targetSheet) {
      targetSheet = ss.insertSheet(sheetName);
      targetSheet.appendRow(headers);
      // 첫 행 디자인 가독성 확보 (볼드 처리 및 배경색 하이라이트)
      targetSheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#F1F5F9");
    }
    
    // 3. 최하단 행에 데이터 자동 추가 적치
    targetSheet.appendRow(rowData);
    
    // 최종 가공 완료 응답 반환
    return output.setContent(JSON.stringify({status: "SUCCESS", sheet: sheetName}))
                 .setMimeType(ContentService.MimeType.JSON);
                 
  } catch(error) {
    // 예외 발생 시 에러 추적 결과 반환
    return output.setContent(JSON.stringify({status: "ERROR", message: error.toString()}))
                 .setMimeType(ContentService.MimeType.JSON);
  }
}

// GET 요청에 대한 기본 보안 확인 테스트 핑
function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'reading') return readingStats_(e);   // 성경 통독 현황
  if (e && e.parameter && e.parameter.action === 'bulletin') return bulletinGet_(e);   // 게시된 주보
  if (e && e.parameter && e.parameter.action === 'sheet') return sheetGet_(e);         // 게시된 악보 그림
  if (e && e.parameter && e.parameter.action === 'receiptInfo') return receiptInfo_();  // 기부금 영수증 신청 받는지
  return ContentService.createTextOutput("스마트 주보 클라우드 서버 엔진 작동 중.");
}
function saveSpecialRecord_(e) {
  var p = e.parameter;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var name = String(p.recordTitle || '특별기록').replace(/[\[\]\*\?\/\\:]/g, ' ').trim().slice(0, 90) || '특별기록';
    var sheet = ss.getSheetByName(name) || ss.insertSheet(name);

    var fields = [];
    try { fields = JSON.parse(p.fieldsJson || '[]'); } catch (err) { fields = []; }

    var fixed = ['제출일시', '이름', '목장/셀', '제출구분', '작성 항목 수'];
    var header = sheet.getLastRow() > 0
      ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(String)
      : [];
    if (header.length === 0) header = fixed.slice();
    // 기존 열의 순서는 절대 바꾸지 않고, 새로 생긴 항목만 오른쪽 끝에 덧붙입니다.
    fields.forEach(function (f) { if (f && f.label && header.indexOf(f.label) === -1) header.push(f.label); });
    if (header.indexOf('전체 내용') === -1) header.push('전체 내용');
    if (header.indexOf('기록번호') === -1) header.push('기록번호');   // 수정·삭제할 줄을 찾는 번호

    sheet.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#FEFCBF');
    sheet.setFrozenRows(1);

    // 같은 성도(같은 기록번호)가 이미 낸 줄 찾기
    var idCol = header.indexOf('기록번호') + 1;
    var foundRow = 0;
    var entryId = String(p.entryId || '');
    if (entryId && sheet.getLastRow() > 1) {
      var ids = sheet.getRange(2, idCol, sheet.getLastRow() - 1, 1).getValues();
      for (var i = ids.length - 1; i >= 0; i--) { if (String(ids[i][0]) === entryId) { foundRow = i + 2; break; } }
    }

    // 삭제 요청
    if (p.action === 'delete') {
      if (foundRow) sheet.deleteRow(foundRow);
      return ContentService.createTextOutput('deleted');
    }

    var row = header.map(function () { return ''; });
    var put = function (col, val) { var k = header.indexOf(col); if (k !== -1) row[k] = val; };
    put('제출일시', p.date || new Date());
    put('이름', p.author || '');
    put('목장/셀', p.mokjang || '');
    put('제출구분', foundRow ? '수정 제출' : (p.submitKind || '최초 제출'));
    put('작성 항목 수', p.filled || '');
    fields.forEach(function (f) { if (f && f.label) put(f.label, f.text || ''); });
    put('전체 내용', p.content || '');
    put('기록번호', entryId);

    if (foundRow) {
      sheet.getRange(foundRow, 1, 1, header.length).setValues([row]);   // 원래 줄을 새 내용으로 교체
    } else {
      sheet.appendRow(row);
      foundRow = sheet.getLastRow();
    }
    sheet.getRange(foundRow, 1, 1, header.length).setWrap(true).setVerticalAlignment('top');
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('ok');
}


/* ============================================================
 * 성경 통독 (v8)
 * 시트 '5_통독체크'에 한 줄씩 쌓입니다. (읽은 날짜·일차·별명·목장·기기번호)
 * - 같은 사람(기기)이 같은 일차를 다시 누르면 줄을 새로 만들지 않고 고칩니다.
 * - '읽었어요 취소'를 누르면 그 줄이 지워집니다.
 * - 앱 홈에 보이는 '오늘 읽은 사람 수·별명, 요일별 인원'은 아래 readingStats_ 가 계산해서 돌려줍니다.
 * ============================================================ */
var READING_SHEET = '5_통독체크';
var READING_HEADER = ['체크일시', '읽은날짜', '일차', '별명', '목장/셀', '별명숨김', '기기번호'];

function getReadingSheet_(create) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(READING_SHEET);
  if (!sh && create) {
    sh = ss.insertSheet(READING_SHEET);
    sh.appendRow(READING_HEADER);
    sh.getRange(1, 1, 1, READING_HEADER.length).setFontWeight('bold').setBackground('#FBEFD3');
    sh.setFrozenRows(1);
    sh.getRange('B:B').setNumberFormat('@');   // 날짜가 달력 서식으로 바뀌지 않게 글자로 고정
    sh.getRange('G:G').setNumberFormat('@');
  }
  return sh;
}

function saveReading_(e) {
  var p = e.parameter;
  var device = String(p.device || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 40);
  var day = String(p.day || '');
  if (!device || !/^\d{1,3}$/.test(day)) return ContentService.createTextOutput('bad');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = getReadingSheet_(true);
    var n = sh.getLastRow(), row = 0;
    if (n > 1) {
      var v = sh.getRange(2, 3, n - 1, 5).getValues();   // C~G: 일차, 별명, 목장, 숨김, 기기
      for (var i = v.length - 1; i >= 0; i--) {
        if (String(v[i][0]) === day && String(v[i][4]) === device) { row = i + 2; break; }
      }
    }
    var readDate = String(p.readDate || '').slice(0, 10);
    if (p.action === 'uncheck') {
      if (row) { sh.deleteRow(row); }
      CacheService.getScriptCache().remove('rd_' + readDate);
      return ContentService.createTextOutput('deleted');
    }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(readDate)) return ContentService.createTextOutput('bad date');
    var hidden = p.hidden ? '숨김' : '';
    var nick = hidden ? '' : String(p.nick || '').replace(/[\r\n\t]+/g, ' ').slice(0, 12);
    var rowValues = [[p.date || new Date(), readDate, Number(day), nick, String(p.mokjang || '').slice(0, 30), hidden, device]];
    if (row) {
      sh.getRange(row, 1, 1, 7).setValues(rowValues);
    } else {
      sh.appendRow(rowValues[0]);
    }
    CacheService.getScriptCache().remove('rd_' + readDate);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function readingStats_(e) {
  var date = String((e.parameter && e.parameter.date) || '').slice(0, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) date = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  var cache = CacheService.getScriptCache(), key = 'rd_' + date, hit = cache.get(key);
  var json = ContentService.MimeType.JSON;
  if (hit) return ContentService.createTextOutput(hit).setMimeType(json);

  var result = { status: 'OK', date: date, count: 0, names: [], week: [] };
  var sh = getReadingSheet_(false);
  if (sh && sh.getLastRow() > 1) {
    var d = new Date(date + 'T00:00:00Z');
    var offset = (d.getUTCDay() + 6) % 7;                       // 월요일부터 시작
    var days = [];
    for (var k = 0; k < 7; k++) {
      days.push(Utilities.formatDate(new Date(d.getTime() + (k - offset) * 86400000), 'UTC', 'yyyy-MM-dd'));
    }
    var v = sh.getRange(2, 1, sh.getLastRow() - 1, 7).getDisplayValues();
    var perDay = {};                                           // 날짜 → { 기기번호: true }
    days.forEach(function (x) { perDay[x] = {}; });
    var seenName = {};
    for (var i = v.length - 1; i >= 0; i--) {                  // 최근에 읽은 사람이 먼저 나오게 아래에서 위로
      var rd = String(v[i][1]), dev = String(v[i][6]);
      if (!perDay[rd]) continue;
      perDay[rd][dev] = true;
      if (rd === date && v[i][3] && !seenName[dev] && result.names.length < 40) {
        seenName[dev] = true;
        result.names.push(String(v[i][3]));
      }
    }
    days.forEach(function (x) { result.week.push({ date: x, count: Object.keys(perDay[x]).length }); });
    result.count = Object.keys(perDay[date] || {}).length;
  }
  var text = JSON.stringify(result);
  cache.put(key, text, 30);                                    // 30초 동안은 같은 결과를 재사용해 시트 부담을 줄임
  return ContentService.createTextOutput(text).setMimeType(json);
}


/* ======================================================================
 * 주보 게시 (v9, 2026-12-20)
 * 관리자가 '게시'를 누르면 주보 내용은 드라이브의 bulletin.json 하나에,
 * 악보 그림은 드라이브 '악보' 폴더에 저장됩니다. 성도 앱은 열 때 새 게시본이
 * 있는지 확인해 받아 갑니다.
 *
 * 처음 한 번만 할 일
 *  1) 이 스크립트에 연결된 구글 시트를 열고 메뉴 [스마트 주보] → [게시 키 정하기]
 *     (또는 Apps Script 편집기 → 프로젝트 설정 → 스크립트 속성에 PUBLISH_KEY 추가)
 *  2) 배포 → 배포 관리 → 수정 → 새 버전 → 배포 (드라이브 권한 승인 화면이 한 번 뜹니다)
 * 게시 키는 코드에 적지 않습니다. 스크립트 속성에만 저장됩니다.
 * ====================================================================== */
var PUBLISH_CONFIG = {
  FOLDER_NAME: '스마트주보_게시',      // 내 드라이브에 만들어지는 게시 폴더 이름
  SHEETS_FOLDER_NAME: '악보',          // 게시 폴더 안의 악보 폴더 이름
  CONTENT_FILE_NAME: 'bulletin.json',  // 게시본 파일 이름
  LOG_SHEET: '6_게시기록',             // 게시할 때마다 한 줄씩 남는 시트 탭
  CACHE_SECONDS: 120,                  // 게시본을 서버 메모리에 두는 시간
  SHEET_CACHE_SECONDS: 21600,          // 악보 그림을 서버 메모리에 두는 시간(6시간)
  TOKEN_DAYS: 30,                      // 관리자 기기 권한 유지 기간
  MAX_FAILS: 5,                        // 키를 이만큼 틀리면
  LOCK_SECONDS: 600,                   // 이 시간 동안 잠급니다
  MAX_CONTENT_CHARS: 1500000,
  MAX_IMAGE_BYTES: 8000000
};

function pubProps_() { return PropertiesService.getScriptProperties(); }
function pubJson_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- 큰 글을 여러 칸으로 나눠 캐시에 넣기 (한 칸 100KB 제한) ---------- */
function pubCachePut_(key, text, seconds) {
  var cache = CacheService.getScriptCache(), size = 30000, n = Math.ceil(text.length / size), obj = {};
  if (n > 60) return;                              // 너무 크면 캐시하지 않음
  for (var i = 0; i < n; i++) obj[key + '_' + i] = text.substr(i * size, size);
  obj[key + '_n'] = String(n);
  try { cache.putAll(obj, seconds); } catch (err) { }
}
function pubCacheGet_(key) {
  var cache = CacheService.getScriptCache(), n = Number(cache.get(key + '_n') || 0);
  if (!n) return null;
  var keys = []; for (var i = 0; i < n; i++) keys.push(key + '_' + i);
  var got = cache.getAll(keys), out = '';
  for (var j = 0; j < n; j++) { if (got[keys[j]] == null) return null; out += got[keys[j]]; }
  return out;
}

/* ---------- 폴더 ---------- */
function pubFolder_(propName, name, parent) {
  var p = pubProps_(), f = pubOpenFolder_(p.getProperty(propName));
  if (f) return f;
  // 동시에 온 요청이 폴더를 여러 개 만들지 않도록 한 번에 하나씩 처리
  var lock = LockService.getScriptLock(), mine = !lock.hasLock();
  if (mine) lock.waitLock(20000);
  try {
    Utilities.sleep(500);
    f = pubOpenFolder_(p.getProperty(propName));
    if (f) return f;
    // 같은 이름의 폴더가 있으면 가장 먼저 만든 것을 다시 씁니다
    var it = (parent || DriveApp.getRootFolder()).getFoldersByName(name), best = null;
    while (it.hasNext()) {
      var c = it.next();
      if (!c.isTrashed() && (!best || c.getDateCreated() < best.getDateCreated())) best = c;
    }
    f = best || (parent ? parent.createFolder(name) : DriveApp.createFolder(name));
    p.setProperty(propName, f.getId());
    return f;
  } finally {
    if (mine) lock.releaseLock();
  }
}
function pubOpenFolder_(id) {
  if (!id) return null;
  try { var f = DriveApp.getFolderById(id); return f.isTrashed() ? null : f; } catch (err) { return null; }
}
function pubMainFolder_() { return pubFolder_('PUBLISH_FOLDER_ID', PUBLISH_CONFIG.FOLDER_NAME, null); }
function pubSheetsFolder_() { return pubFolder_('SHEETS_FOLDER_ID', PUBLISH_CONFIG.SHEETS_FOLDER_NAME, pubMainFolder_()); }

/* ---------- 인증 ---------- */
function pubSecret_() {
  var p = pubProps_(), s = p.getProperty('TOKEN_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('TOKEN_SECRET', s); }
  return s;
}
function pubKeyStamp_(key) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, key + '|' + pubSecret_(), Utilities.Charset.UTF_8)).slice(0, 16);
}
function pubSign_(payload) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payload, pubSecret_())); }
function pubSafeEqual_(a, b) {
  a = String(a); b = String(b);
  var r = a.length ^ b.length, n = Math.max(a.length, b.length);
  for (var i = 0; i < n; i++) r |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return r === 0;
}
function pubMakeToken_(device) {
  var key = pubProps_().getProperty('PUBLISH_KEY');
  var exp = Date.now() + PUBLISH_CONFIG.TOKEN_DAYS * 86400000;
  var payload = Utilities.base64EncodeWebSafe(JSON.stringify({ d: String(device || '').slice(0, 60), e: exp, k: pubKeyStamp_(key) }), Utilities.Charset.UTF_8);
  return { token: payload + '.' + pubSign_(payload), expires: exp };
}
function pubCheckToken_(t) {
  if (typeof t !== 'string') return false;
  var i = t.indexOf('.');
  if (i < 1) return false;
  var payload = t.slice(0, i), sig = t.slice(i + 1);
  if (!pubSafeEqual_(sig, pubSign_(payload))) return false;
  var key = pubProps_().getProperty('PUBLISH_KEY');
  if (!key) return false;
  try {
    var o = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(payload)).getDataAsString('UTF-8'));
    return Number(o.e) > Date.now() && o.k === pubKeyStamp_(key);
  } catch (err) { return false; }
}
function pubAuth_(b) {
  var key = pubProps_().getProperty('PUBLISH_KEY');
  if (!key) return { ok: false, code: 'NO_KEY' };
  var cache = CacheService.getScriptCache(), fails = Number(cache.get('pub_fails') || 0);
  if (fails >= PUBLISH_CONFIG.MAX_FAILS) return { ok: false, code: 'LOCKED' };
  if (!pubSafeEqual_(String(b.key || ''), key)) {
    cache.put('pub_fails', String(fails + 1), PUBLISH_CONFIG.LOCK_SECONDS);
    return { ok: false, code: 'BAD_KEY' };
  }
  cache.remove('pub_fails');
  var t = pubMakeToken_(b.device);
  return { ok: true, token: t.token, expires: t.expires };
}

/* ---------- 관리자 요청 (POST, 본문은 JSON 글) ---------- */
function publishApi_(b) {
  try {
    var a = String(b.action || '');
    if (a === 'auth') return pubJson_(pubAuth_(b));
    if (!pubCheckToken_(b.token)) return pubJson_({ ok: false, code: 'AUTH' });
    if (a === 'verify') return pubJson_({ ok: true });
    if (a === 'publish') return pubJson_(pubPublish_(b));
    if (a === 'uploadSheet') return pubJson_(pubUploadSheet_(b));
    return pubJson_({ ok: false, code: 'BAD_ACTION' });
  } catch (err) {
    return pubJson_({ ok: false, code: 'ERROR', message: String(err) });
  }
}

function pubPublish_(b) {
  var c = b.content;
  if (!c || typeof c !== 'object' || Array.isArray(c)) return { ok: false, code: 'BAD_CONTENT' };
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var p = pubProps_(), prev = Number(p.getProperty('CONTENT_VERSION') || 0), version = Date.now();
    if (version <= prev) version = prev + 1;
    var doc = JSON.stringify({ version: version, publishedAt: new Date(version).toISOString(), content: c });
    if (doc.length > PUBLISH_CONFIG.MAX_CONTENT_CHARS) return { ok: false, code: 'TOO_BIG' };
    var fid = p.getProperty('CONTENT_FILE_ID'), file = null;
    if (fid) { try { file = DriveApp.getFileById(fid); if (file.isTrashed()) file = null; } catch (err) { file = null; } }
    if (file) file.setContent(doc);
    else {
      file = pubMainFolder_().createFile(PUBLISH_CONFIG.CONTENT_FILE_NAME, doc, 'application/json');
      p.setProperty('CONTENT_FILE_ID', file.getId());
    }
    p.setProperty('CONTENT_VERSION', String(version));
    pubCachePut_('pub_doc', doc, PUBLISH_CONFIG.CACHE_SECONDS);
    try { pubLog_(version, c); } catch (err) { }
    return { ok: true, version: version };
  } finally {
    lock.releaseLock();
  }
}

function pubLog_(version, c) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return;
  var sh = ss.getSheetByName(PUBLISH_CONFIG.LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(PUBLISH_CONFIG.LOG_SHEET);
    sh.appendRow(['게시일시', '버전', '주보 날짜', '설교 제목', '이번 주 악보 수', '지난 주보 수']);
    sh.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#E5E6F2');
    sh.setFrozenRows(1);
    sh.getRange('B:B').setNumberFormat('@');
  }
  sh.appendRow([Utilities.formatDate(new Date(version), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'), String(version),
    String(c.bulletinDate || ''), String(c.sermonTitle || ''), (c.musicSheets || []).length, (c.bulletinHistory || []).length]);
}

function pubUploadSheet_(b) {
  var folder = pubSheetsFolder_(), stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd_HHmmss');
  if (b.sourceId) {                                // 드라이브 공유 링크로 추가한 악보: 악보 폴더로 복사
    var src = DriveApp.getFileById(String(b.sourceId));
    if (!/^image\//.test(src.getMimeType())) return { ok: false, code: 'NOT_IMAGE' };
    return { ok: true, id: src.makeCopy(src.getName(), folder).getId() };
  }
  var m = /^data:(image\/(jpeg|png|webp|gif));base64,([A-Za-z0-9+\/=]+)$/.exec(String(b.data || ''));
  if (!m) return { ok: false, code: 'BAD_IMAGE' };
  var bytes = Utilities.base64Decode(m[3]);
  if (bytes.length > PUBLISH_CONFIG.MAX_IMAGE_BYTES) return { ok: false, code: 'TOO_BIG' };
  var base = String(b.name || '악보').replace(/[\\\/:*?"<>|\r\n]+/g, ' ').slice(0, 60);
  var ext = m[2] === 'jpeg' ? '.jpg' : '.' + m[2];
  var file = folder.createFile(Utilities.newBlob(bytes, m[1], base + '_' + stamp + ext));
  return { ok: true, id: file.getId() };
}

/* ---------- 성도 앱 요청 (GET) ---------- */
function bulletinGet_(e) {
  var version = Number(pubProps_().getProperty('CONTENT_VERSION') || 0);
  var since = Number((e.parameter && e.parameter.since) || 0);
  if (!version) return pubJson_({ status: 'OK', version: 0, empty: true });
  if (since >= version) return pubJson_({ status: 'OK', version: version, unchanged: true });
  var head = '{"version":' + version + ',';
  var doc = pubCacheGet_('pub_doc');
  if (!doc || doc.indexOf(head) !== 0) {
    var fid = pubProps_().getProperty('CONTENT_FILE_ID');
    if (!fid) return pubJson_({ status: 'ERROR', code: 'NO_FILE' });
    doc = DriveApp.getFileById(fid).getBlob().getDataAsString('UTF-8');
    if (doc.indexOf(head) !== 0) return pubJson_({ status: 'ERROR', code: 'STALE' });
    pubCachePut_('pub_doc', doc, PUBLISH_CONFIG.CACHE_SECONDS);
  }
  return ContentService.createTextOutput('{"status":"OK",' + doc.slice(1)).setMimeType(ContentService.MimeType.JSON);
}

function sheetGet_(e) {
  var id = String((e.parameter && e.parameter.id) || '');
  if (!/^[A-Za-z0-9_-]{10,}$/.test(id)) return pubJson_({ status: 'ERROR', code: 'BAD_ID' });
  var hit = pubCacheGet_('sh_' + id);
  if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
  var file;
  try { file = DriveApp.getFileById(id); } catch (err) { return pubJson_({ status: 'ERROR', code: 'NOT_FOUND' }); }
  var folderId = pubSheetsFolder_().getId(), parents = file.getParents(), inside = false;
  while (parents.hasNext()) { if (parents.next().getId() === folderId) { inside = true; break; } }
  if (!inside || file.isTrashed()) return pubJson_({ status: 'ERROR', code: 'NOT_FOUND' });   // 악보 폴더 밖 파일은 내주지 않음
  var blob = file.getBlob();
  var out = JSON.stringify({ status: 'OK', id: id, mime: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) });
  pubCachePut_('sh_' + id, out, PUBLISH_CONFIG.SHEET_CACHE_SECONDS);
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 시트 메뉴 ---------- */
function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('스마트 주보')
      .addItem('게시 키 정하기', 'setPublishKeyFromMenu')
      .addItem('게시 상태 보기', 'showPublishStatus')
      .addSeparator()
      .addItem('기부금 영수증 신청 시트 열기', 'openReceiptSheet')
      .addItem('기부금 영수증 번호 보기', 'showReceiptNumbers')
      .addToUi();
  } catch (err) { }
}
function setPublishKeyFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('게시 키 정하기', '관리자 모드와 게시에 쓸 키를 입력하세요 (6자 이상).\n주보 파일 안의 관리자 비밀번호와 다른 값으로 정해 주세요.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var k = String(r.getResponseText() || '').trim();
  if (k.length < 6) { ui.alert('6자 이상으로 정해 주세요.'); return; }
  pubProps_().setProperty('PUBLISH_KEY', k);
  CacheService.getScriptCache().remove('pub_fails');
  ui.alert('게시 키를 저장했습니다. 이전에 권한을 받은 기기는 다음에 키를 한 번 더 입력하게 됩니다.');
}
function showPublishStatus() {
  var p = pubProps_(), v = Number(p.getProperty('CONTENT_VERSION') || 0);
  SpreadsheetApp.getUi().alert('게시 키: ' + (p.getProperty('PUBLISH_KEY') ? '정해 둠' : '아직 없음') +
    '\n마지막 게시: ' + (v ? Utilities.formatDate(new Date(v), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') : '없음'));
}

/* ======================= 기부금 영수증 신청 =======================
 * 신청 내용은 이 시트가 아니라 따로 만든 비공개 스프레드시트에 쌓입니다(처음 신청이 들어올 때 자동 생성).
 * 주민등록번호/사업자번호는 '신청목록' 탭에는 가려서(앞자리만) 적고,
 * 전체 번호는 암호화해서 숨긴 탭에 둡니다. 전체 번호는 시트 메뉴 [스마트 주보] → [기부금 영수증 번호 보기]로만 봅니다.
 * 암호 키는 스크립트 속성(RECEIPT_KEY)에 자동으로 만들어지며 코드에는 없습니다.
 */
var RECEIPT_CONFIG = {
  SPREADSHEET_NAME: '기부금 영수증 신청 (비공개)',
  LIST_SHEET: '신청목록',
  SECRET_SHEET: '번호_암호화',
  MAX_PER_10MIN: 30
};

function receiptInfo_() {
  return ContentService.createTextOutput(JSON.stringify({ status: 'OK', receipt: true })).setMimeType(ContentService.MimeType.JSON);
}

function receiptKey_() {
  var p = PropertiesService.getScriptProperties(), k = p.getProperty('RECEIPT_KEY');
  if (!k) {
    var seed = Utilities.getUuid() + Utilities.getUuid() + Date.now() + Math.random();
    k = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, seed));
    p.setProperty('RECEIPT_KEY', k);
  }
  return Utilities.base64Decode(k);
}
// HMAC-SHA256로 만든 키 흐름과 XOR (매번 다른 난수 nonce). 결과: base64(nonce 16바이트 + 암호문 + 확인값 8바이트)
function receiptKeystream_(key, nonce, n) {
  var out = [], i = 0;
  while (out.length < n) { out = out.concat(Utilities.computeHmacSha256Signature(nonce.concat([0x45, i & 255, (i >> 8) & 255]), key)); i++; }
  return out.slice(0, n);
}
function receiptEncrypt_(plain) {
  var key = receiptKey_();
  var nonce = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Math.random() + Date.now()).slice(0, 16);
  var pt = Utilities.newBlob(String(plain)).getBytes(), ks = receiptKeystream_(key, nonce, pt.length), ct = [];
  for (var i = 0; i < pt.length; i++) ct.push(((pt[i] ^ ks[i]) << 24) >> 24);
  var tag = Utilities.computeHmacSha256Signature(nonce.concat(ct).concat([0x54]), key).slice(0, 8);
  return Utilities.base64Encode(nonce.concat(ct).concat(tag));
}
function receiptDecrypt_(b64) {
  var key = receiptKey_(), all = Utilities.base64Decode(String(b64));
  if (all.length < 25) return '';
  var nonce = all.slice(0, 16), ct = all.slice(16, all.length - 8), tag = all.slice(all.length - 8);
  var want = Utilities.computeHmacSha256Signature(nonce.concat(ct).concat([0x54]), key).slice(0, 8);
  for (var j = 0; j < 8; j++) if ((want[j] & 255) !== (tag[j] & 255)) return '(확인 실패)';
  var ks = receiptKeystream_(key, nonce, ct.length), pt = [];
  for (var i = 0; i < ct.length; i++) pt.push(((ct[i] ^ ks[i]) << 24) >> 24);
  return Utilities.newBlob(pt).getDataAsString();
}

function receiptBook_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('RECEIPT_SHEET_ID'), book = null;
  if (id) { try { book = SpreadsheetApp.openById(id); } catch (err) { book = null; } }
  if (!book) {
    book = SpreadsheetApp.create(RECEIPT_CONFIG.SPREADSHEET_NAME);
    p.setProperty('RECEIPT_SHEET_ID', book.getId());
    var list = book.getSheets()[0];
    list.setName(RECEIPT_CONFIG.LIST_SHEET);
    list.appendRow(['접수번호', '신청일시', '이름/상호명', '주소', '구분', '주민/사업자번호(가림)', '요청 사항', '개인정보 동의', '처리 상태', '처리 메모']);
    list.setFrozenRows(1);
    var sec = book.insertSheet(RECEIPT_CONFIG.SECRET_SHEET);
    sec.appendRow(['접수번호', '암호화된 번호 (메뉴의 [기부금 영수증 번호 보기]로 확인)']);
    try { sec.hideSheet(); } catch (err) { }
  }
  return book;
}

function receiptMask_(d) {
  if (d.length === 13) return d.slice(0, 6) + '-' + d.charAt(6) + '******';
  if (d.length === 10) return d.slice(0, 3) + '-' + d.slice(3, 5) + '-*****';
  return '*****';
}
function receiptClean_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').replace(/^[=+\-@]+/, '').trim().slice(0, max); }

function receiptSubmit_(b) {
  if (b.website) return pubJson_({ ok: true, ticket: '' });   // 자동 입력 로봇
  var name = receiptClean_(b.name, 60), addr = receiptClean_(b.address, 200), note = receiptClean_(b.note, 1000);
  var d = String(b.idNumber || '').replace(/[^0-9]/g, '');
  if (!name || addr.length < 5 || (d.length !== 13 && d.length !== 10) || b.agree !== true) return pubJson_({ ok: false, code: 'BAD_INPUT' });
  var cache = CacheService.getScriptCache(), cnt = Number(cache.get('rcpt_cnt') || 0);
  if (cnt >= RECEIPT_CONFIG.MAX_PER_10MIN) return pubJson_({ ok: false, code: 'BUSY' });
  cache.put('rcpt_cnt', String(cnt + 1), 600);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var book = receiptBook_(), list = book.getSheetByName(RECEIPT_CONFIG.LIST_SHEET), sec = book.getSheetByName(RECEIPT_CONFIG.SECRET_SHEET);
    var now = new Date(), ticket = 'R' + Utilities.formatDate(now, 'Asia/Seoul', 'yyMMdd') + '-' + String(Math.max(1, list.getLastRow())).padStart(3, '0');
    var when = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    list.appendRow([ticket, when, name, addr, d.length === 13 ? '개인' : '사업자', receiptMask_(d), note, '동의함 ' + when, '접수', '']);
    sec.appendRow([ticket, receiptEncrypt_(d)]);
    d = '';
    return pubJson_({ ok: true, ticket: ticket });
  } finally {
    lock.releaseLock();
  }
}

/* 시트 메뉴: 전체 번호 보기 (담당자용) */
function receiptListPlain_() {
  var book = receiptBook_(), list = book.getSheetByName(RECEIPT_CONFIG.LIST_SHEET), sec = book.getSheetByName(RECEIPT_CONFIG.SECRET_SHEET);
  var lr = list.getLastRow(), sr = sec.getLastRow(), enc = {};
  if (sr > 1) sec.getRange(2, 1, sr - 1, 2).getValues().forEach(function (r) { enc[r[0]] = r[1]; });
  if (lr < 2) return [];
  return list.getRange(2, 1, lr - 1, 9).getValues().map(function (r) {
    return { ticket: r[0], when: r[1], name: r[2], address: r[3], kind: r[4], number: enc[r[0]] ? receiptDecrypt_(enc[r[0]]) : '', note: r[6], state: r[8] };
  });
}
function showReceiptNumbers() {
  var rows = receiptListPlain_(), esc = function (s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  var html = '<div style="font-family:sans-serif;font-size:13px"><p style="color:#9B2C2C">이 창에는 전체 주민등록번호/사업자번호가 보입니다. 영수증 발급에만 쓰고, 복사한 내용은 쓰고 나서 지워 주세요.</p>' +
    '<table border="1" cellpadding="4" style="border-collapse:collapse;width:100%"><tr><th>접수번호</th><th>이름/상호명</th><th>주소</th><th>번호</th><th>상태</th></tr>' +
    rows.map(function (r) { return '<tr><td>' + esc(r.ticket) + '</td><td>' + esc(r.name) + '</td><td>' + esc(r.address) + '</td><td>' + esc(r.number) + '</td><td>' + esc(r.state) + '</td></tr>'; }).join('') +
    '</table>' + (rows.length ? '' : '<p>아직 신청이 없습니다.</p>') + '</div>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(820).setHeight(520), '기부금 영수증 신청 (전체 번호)');
}
function openReceiptSheet() {
  var book = receiptBook_(), url = book.getUrl();
  var html = '<div style="font-family:sans-serif;font-size:14px;line-height:1.7">기부금 영수증 신청 시트(비공개)입니다.<br>' +
    '<a href="' + url + '" target="_blank">여기를 눌러 여세요</a><br><span style="color:#888;font-size:12px">이 시트는 공유하지 마세요. 번호는 가려져 있고, 전체 번호는 메뉴의 [기부금 영수증 번호 보기]로 봅니다.</span></div>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(420).setHeight(170), '기부금 영수증 신청 시트');
}
