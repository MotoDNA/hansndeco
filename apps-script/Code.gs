/**
 * 한스앤데코 홈페이지 서버 (Google Apps Script) — hansndeco.kr
 *
 * 하는 일
 *  1) 관리자 페이지(hansndeco.kr/admin)에서 고친 문구·사진·작업 사례를 이 시트 '내용' 탭에 저장하고, 홈페이지가 읽어 갑니다.
 *  2) 저장할 때마다 '기록' 탭에 바로 전 내용을 남겨 되돌릴 수 있습니다.
 *  3) 관리자 페이지에서 올린 사진은 드라이브 '한스앤데코 홈페이지 사진' 폴더에 저장합니다(링크가 있는 사람 보기).
 *  4) 홈페이지 상담 신청을 '상담접수' 탭에 저장합니다. 대표님 폰 알림(카톡·문자)은 DNA LABS 상담알림 허브가 보냅니다.
 *  5) 홈페이지 리뷰를 '리뷰' 탭에 저장합니다. 작성자는 글 쓸 때 정한 비밀번호로만 수정·삭제할 수 있고, 관리자는 숨기기·삭제할 수 있습니다.
 *
 * 처음 한 번: 위쪽 함수 목록에서 setup 을 골라 ▶실행 → 권한 허용
 *   - 시트 탭이 만들어지고, 첫 관리자 비밀번호가 '관리자 안내' 탭 B3 칸에 적힙니다.
 * 그다음: 배포 > 새 배포 > 웹 앱 / 실행: 나 / 액세스: 모든 사용자 → 나온 주소(…/exec)를 홈페이지에 넣습니다.
 * 스크립트 속성(선택): REQ_PW = ONEMILL 수정요청 접수 비밀번호 (관리자 [자동수정요청]에서 바로 들어가기)
 */

var DATA_SHEET = '내용', LOG_SHEET = '기록', CONTACT_SHEET = '상담접수', INFO_SHEET = '관리자 안내', REVIEW_SHEET = '리뷰';
var CHUNK = 40000, MAX_CELLS = 20;
var MAX_FAILS = 8;
var MAX_UPLOAD_MB = 8;
var HEAD = ['접수 시각', '성함', '연락처', '단지명', '평형', '상담 분야', '희망 시기', '예산', '메시지', '접수 경로', '알림', '처리', '번호'];
var RHEAD = ['번호', '작성 시각', '내용(JSON)', '비밀번호 확인값', '공개'];

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('이 스크립트는 구글 시트의 [확장 프로그램 > Apps Script]에서 만들어야 합니다.');
  var data = ss.getSheetByName(DATA_SHEET) || ss.insertSheet(DATA_SHEET);
  var log = ss.getSheetByName(LOG_SHEET) || ss.insertSheet(LOG_SHEET);
  var info = ss.getSheetByName(INFO_SHEET) || ss.insertSheet(INFO_SHEET, 0);
  contactSheet_(); reviewSheet_();
  data.getRange('A1').setValue('홈페이지 내용 (직접 고치지 마세요. 관리자 페이지에서 고칩니다)');
  if (log.getLastRow() === 0) log.appendRow(['저장 시각', '메모', '저장 전 내용(되돌리기용)']);
  log.getRange('A:A').setNumberFormat('@');
  var props = PropertiesService.getScriptProperties();
  info.getRange('A1').setValue('한스앤데코 홈페이지 관리자 안내').setFontWeight('bold');
  info.getRange('A2').setValue('관리자 페이지');
  info.getRange('B2').setValue('https://hansndeco.kr/admin');
  info.getRange('A3').setValue('첫 비밀번호');
  if (!props.getProperty('ADMIN_HASH')) {
    var pw = randomPw_();
    setPw_(pw);
    info.getRange('B3').setValue(pw);
    info.getRange('C3').setValue('← 고객에게 전달한 뒤, 고객이 [비밀번호 설정]에서 바꾸면 이 칸은 저절로 지워집니다.');
  }
  info.setColumnWidth(1, 120); info.setColumnWidth(2, 260);
  photoFolder_();
  return '준비 완료';
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('관리자').addItem('비밀번호 새로 정하기', 'resetPasswordFromSheet').addToUi();
}
function resetPasswordFromSheet() {
  var ui = SpreadsheetApp.getUi();
  var r1 = ui.prompt('관리자 비밀번호 새로 정하기', '새 비밀번호를 입력하세요 (8자 이상, 영어·숫자 권장).', ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  var p1 = String(r1.getResponseText() || '').trim();
  if (p1.length < 8) { ui.alert('8자 이상으로 정해 주세요. 비밀번호는 바뀌지 않았습니다.'); return; }
  var r2 = ui.prompt('한 번 더 확인', '같은 비밀번호를 한 번 더 입력하세요.', ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;
  if (String(r2.getResponseText() || '').trim() !== p1) { ui.alert('두 번 입력한 비밀번호가 서로 달라요. 비밀번호는 바뀌지 않았습니다.'); return; }
  setPw_(p1);
  CacheService.getScriptCache().remove('fails');
  var info = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(INFO_SHEET);
  if (info) { info.getRange('A3').setValue('비밀번호'); info.getRange('B3').setValue('(시트 메뉴로 새로 정함 · 여기에 적지 않음)'); info.getRange('C3').setValue(Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + ' 변경'); }
  ui.alert('관리자 비밀번호를 바꿨습니다. 새 비밀번호를 고객에게 직접 알려 주세요.');
}

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) || 'content';
  if (action === 'content') return out_(readContent_());
  if (action === 'reviews') return out_({ ok: true, items: reviewsPublic_() });
  return out_({ ok: true, service: 'hansndeco' });
}

function doPost(e) {
  var req = {};
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return out_({ ok: false, error: '요청 형식이 올바르지 않습니다.' }); }
  try {
    if (!req.action || req.action === 'contact') return out_(contact_(req));
    if (req.action === 'review') return out_(review_(req));
  } catch (err) { return out_({ ok: false, error: String(err.message || err) }); }

  var gate = checkPw_(req.password);
  if (gate) return out_({ ok: false, error: gate });
  try {
    switch (req.action) {
      case 'login': return out_({ ok: true });
      case 'save': return out_(save_(req.content, req.note));
      case 'history': return out_({ ok: true, items: history_() });
      case 'restore': return out_(restore_(req.time));
      case 'upload': return out_(upload_(req));
      case 'setpw': return out_(changePw_(req.newPassword));
      case 'inbox': return out_({ ok: true, items: inbox_() });
      case 'inboxDone': return out_(inboxSet_(req.id, req.done));
      case 'inboxDel': return out_(inboxDel_(req.id));
      case 'reviewsAdmin': return out_({ ok: true, items: reviewsAll_() });
      case 'reviewShow': return out_(reviewShow_(req.id, req.show));
      case 'reviewDel': return out_(reviewDelAdmin_(req.id));
      case 'reqpw': return out_({ ok: true, pw: PropertiesService.getScriptProperties().getProperty('REQ_PW') || '' });
      default: return out_({ ok: false, error: '알 수 없는 요청입니다.' });
    }
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  }
}

/* ---------------- 비밀번호 ---------------- */
function randomPw_() {
  var c = 'abcdefghjkmnpqrstuvwxyz23456789', s = '';
  for (var i = 0; i < 10; i++) s += c.charAt(Math.floor(Math.random() * c.length));
  return s;
}
function hashPw_(salt, pw) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pw, Utilities.Charset.UTF_8)); }
function setPw_(pw) {
  var salt = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperties({ ADMIN_SALT: salt, ADMIN_HASH: hashPw_(salt, pw) });
}
function checkPw_(pw) {
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('fails') || 0);
  if (fails >= MAX_FAILS) return '비밀번호를 여러 번 틀려서 10분 동안 잠겼습니다. 잠시 후 다시 시도해 주세요.';
  var p = PropertiesService.getScriptProperties();
  var salt = p.getProperty('ADMIN_SALT'), h = p.getProperty('ADMIN_HASH');
  if (!h) return '관리자 비밀번호가 아직 설정되지 않았습니다. 제작사에 문의해 주세요.';
  if (hashPw_(salt, String(pw || '')) !== h) { cache.put('fails', String(fails + 1), 600); return '비밀번호가 맞지 않습니다.'; }
  return '';
}
function changePw_(np) {
  np = String(np || '');
  if (np.length < 8) return { ok: false, error: '새 비밀번호는 8자 이상으로 정해 주세요.' };
  setPw_(np);
  var info = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(INFO_SHEET);
  if (info) { info.getRange('B3').setValue('(고객이 바꿨습니다)'); info.getRange('C3').setValue(Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + ' 변경'); }
  return { ok: true };
}

/* ---------------- 내용 저장·읽기 ---------------- */
function readRaw_() {
  var d = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DATA_SHEET);
  var v = d.getRange(2, 1, MAX_CELLS, 1).getValues();
  return v.map(function (r) { return String(r[0] || ''); }).join('');
}
function writeRaw_(text) {
  var d = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DATA_SHEET);
  var cells = [];
  for (var i = 0; i < MAX_CELLS; i++) cells.push([text.slice(i * CHUNK, (i + 1) * CHUNK)]);
  d.getRange(2, 1, MAX_CELLS, 1).setNumberFormat('@').setValues(cells);
}
function readContent_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('content');
  if (hit) return JSON.parse(hit);
  var raw = readRaw_();
  var c = raw ? JSON.parse(raw) : {};
  var t = JSON.stringify(c);
  if (t.length < 90000) cache.put('content', t, 300);
  return c;
}
function save_(content, note) {
  if (!content || typeof content !== 'object' || Array.isArray(content)) return { ok: false, error: '저장할 내용이 비어 있습니다.' };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, error: '다른 저장이 진행 중입니다. 잠시 후 다시 눌러 주세요.' };
  try {
    content.updated = new Date().toISOString();
    var text = JSON.stringify(content);
    if (text.length > CHUNK * MAX_CELLS) return { ok: false, error: '내용이 너무 깁니다. 제작사에 문의해 주세요.' };
    var before = readRaw_();
    writeRaw_(text);
    var log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG_SHEET);
    log.appendRow([content.updated, String(note || '저장').slice(0, 200), before.length < 49000 ? before : '(너무 길어 생략)']);
    var rows = log.getLastRow() - 1;
    if (rows > 100) log.deleteRows(2, rows - 100);
    CacheService.getScriptCache().remove('content');
    return { ok: true, updated: content.updated };
  } finally { lock.releaseLock(); }
}
function history_() {
  var log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG_SHEET);
  var n = log.getLastRow() - 1;
  if (n <= 0) return [];
  var take = Math.min(n, 20);
  var vals = log.getRange(log.getLastRow() - take + 1, 1, take, 2).getValues();
  return vals.reverse().map(function (r) { return { time: String(r[0]), note: String(r[1]) }; });
}
/** time 에 저장하기 '바로 전' 내용으로 되돌립니다 */
function restore_(time) {
  var log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG_SHEET);
  var n = log.getLastRow() - 1;
  if (n <= 0) return { ok: false, error: '되돌릴 기록이 없습니다.' };
  var vals = log.getRange(2, 1, n, 3).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]) === String(time)) {
      var snap = String(vals[i][2] || '');
      if (snap.charAt(0) !== '{' && snap !== '') return { ok: false, error: '이 기록은 너무 길어서 되돌릴 수 없습니다.' };
      return save_(snap ? JSON.parse(snap) : {}, '되돌리기: ' + time);
    }
  }
  return { ok: false, error: '그 기록을 찾지 못했습니다.' };
}

/* ---------------- 사진 ---------------- */
function photoFolder_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('PHOTO_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder('한스앤데코 홈페이지 사진');
  p.setProperty('PHOTO_FOLDER', f.getId());
  return f;
}
function upload_(req) {
  var mime = String(req.mime || '');
  if (['image/jpeg', 'image/png', 'image/webp'].indexOf(mime) < 0) return { ok: false, error: '사진(JPG·PNG) 파일만 올릴 수 있습니다.' };
  var bytes = Utilities.base64Decode(String(req.data || ''));
  if (bytes.length > MAX_UPLOAD_MB * 1024 * 1024) return { ok: false, error: '사진이 너무 큽니다.' };
  var name = String(req.name || '사진').replace(/[\\/:*?"<>|]/g, '_').slice(0, 120);
  var file = photoFolder_().createFile(Utilities.newBlob(bytes, mime, name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { ok: true, id: file.getId() };
}

/* ---------------- 상담 신청 ---------------- */
function contactSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONTACT_SHEET) || ss.insertSheet(CONTACT_SHEET);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEAD); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#F2EDE2');
  }
  return sh;
}
function contact_(d) {
  if (d.website) return { ok: true };                                  // 로봇 거르기(숨김칸)
  if (!clean_(d.nm) || !clean_(d.ph)) return { ok: false, error: '성함과 연락처를 입력해 주세요.' };
  if (d.t && Date.now() - Number(d.t) < 3000) return { ok: true };
  var cache = CacheService.getScriptCache();
  var dupKey = 'dup_' + hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, clean_(d.ph) + '|' + clean_(d.ms), Utilities.Charset.UTF_8));
  if (cache.get(dupKey)) return { ok: true, dup: true };
  var hourKey = 'h_' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMddHH');
  var n = Number(cache.get(hourKey) || 0);
  if (n >= 30) return { ok: false, error: '잠시 후 다시 시도해 주세요.' };
  cache.put(hourKey, String(n + 1), 3600); cache.put(dupKey, '1', 120);
  var at = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  var sh = contactSheet_();
  var id = Utilities.getUuid().slice(0, 8);
  sh.appendRow([at, d.nm, d.ph, d.apt, d.py, d.kind, d.wh, d.bd, d.ms, d.src, '상담알림 허브', '', id].map(safe_));
  lock.releaseLock();
  return { ok: true };
}
function inbox_() {
  var sh = contactSheet_(), n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  var v = sh.getRange(2, 1, n, HEAD.length).getDisplayValues();
  return v.reverse().slice(0, 300).map(function (r) {
    return { id: r[12], at: r[0], done: !!r[11], d: { nm: r[1], ph: r[2], apt: r[3], py: r[4], kind: r[5], wh: r[6], bd: r[7], ms: r[8], src: r[9] } };
  });
}
function findRow_(sh, col, id) {
  var n = sh.getLastRow() - 1;
  if (n <= 0 || !id) return 0;
  var ids = sh.getRange(2, col, n, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}
function inboxSet_(id, done) {
  var sh = contactSheet_(), r = findRow_(sh, 13, id); if (!r) return { ok: false, error: '그 신청을 찾지 못했습니다.' };
  sh.getRange(r, 12).setValue(done ? '완료' : '');
  return { ok: true };
}
function inboxDel_(id) {
  var sh = contactSheet_(), r = findRow_(sh, 13, id); if (!r) return { ok: false, error: '그 신청을 찾지 못했습니다.' };
  sh.deleteRow(r);
  return { ok: true };
}

/* ---------------- 리뷰 ---------------- */
var RV_KINDS = ['커튼 · 블라인드', '홈스타일링', '인테리어 컨설팅', '침구 · 가구'];
function reviewSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(REVIEW_SHEET) || ss.insertSheet(REVIEW_SHEET);
  if (sh.getLastRow() === 0) { sh.appendRow(RHEAD); sh.setFrozenRows(1); sh.getRange(1, 1, 1, RHEAD.length).setFontWeight('bold').setBackground('#F2EDE2'); }
  return sh;
}
function reviewFolder_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('REVIEW_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder('한스앤데코 리뷰 사진');
  p.setProperty('REVIEW_FOLDER', f.getId());
  return f;
}
function rows_() {
  var sh = reviewSheet_(), n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 1, n, RHEAD.length).getValues().map(function (r, i) {
    var x = {}; try { x = JSON.parse(r[2]); } catch (e) {}
    x.id = String(r[0]); x.show = String(r[4]) !== 'N'; x._row = i + 2; x._pwh = String(r[3]);
    return x;
  });
}
function strip_(x) { var o = {}; for (var k in x) if (k.charAt(0) !== '_') o[k] = x[k]; return o; }
function reviewsPublic_() {
  var c = CacheService.getScriptCache(), hit = c.get('reviews');
  if (hit) return JSON.parse(hit);
  var list = rows_().filter(function (x) { return x.show; }).reverse().map(strip_);
  var t = JSON.stringify(list); if (t.length < 90000) c.put('reviews', t, 120);
  return list;
}
function reviewsAll_() { return rows_().reverse().map(strip_); }
function savePhotos_(arr) {
  var out = [];
  (arr || []).slice(0, 5).forEach(function (p) {
    p = String(p || '');
    if (/^drv:[\w-]{10,}$/.test(p)) { out.push(p); return; }
    var m = p.match(/^data:(image\/(?:jpeg|png|webp));base64,(.+)$/); if (!m) return;
    var bytes = Utilities.base64Decode(m[2]); if (bytes.length > 1.5 * 1024 * 1024) return;
    var f = reviewFolder_().createFile(Utilities.newBlob(bytes, m[1], 'review-' + Date.now() + '.jpg'));
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    out.push('drv:' + f.getId());
  });
  return out;
}
function cleanReview_(r, old) {
  var tags = (r.tags || []).slice(0, 8).map(function (t) { return clean_(t).slice(0, 20); });
  return {
    name: clean_(r.name).slice(0, 20), kind: RV_KINDS.indexOf(r.kind) >= 0 ? r.kind : RV_KINDS[0], home: clean_(r.home).slice(0, 10),
    size: clean_(r.size).slice(0, 10), rating: Math.max(1, Math.min(5, Number(r.rating) || 5)), tags: tags,
    text: clean_(r.text).slice(0, 1000), photos: savePhotos_(r.photos),
    date: old ? old.date : Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd'), ts: old ? old.ts : Date.now(), edited: old ? 1 : 0
  };
}
function review_(q) {
  var sh = reviewSheet_(), cache = CacheService.getScriptCache();
  if (q.website) return { ok: true };
  if (q.op === 'add') {
    var hk = 'rv_' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMddHH'), n = Number(cache.get(hk) || 0);
    if (n >= 15) return { ok: false, error: '잠시 후 다시 시도해 주세요.' };
    var r = q.review || {};
    if (!clean_(r.name) || clean_(r.text).length < 10) return { ok: false, error: '성함과 10자 이상의 리뷰를 써 주세요.' };
    if (!/^[0-9a-f]{64}$/.test(String(q.pwh || ''))) return { ok: false, error: '비밀번호를 다시 입력해 주세요.' };
    var id = 'r' + Date.now().toString(36);
    var x = cleanReview_(r);
    sh.appendRow([id, Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'), JSON.stringify(x), q.pwh, 'Y']);
    cache.put(hk, String(n + 1), 3600); cache.remove('reviews');
    return { ok: true, id: id };
  }
  var all = rows_(), cur = null;
  for (var i = 0; i < all.length; i++) if (all[i].id === String(q.id)) cur = all[i];
  if (!cur) return { ok: false, error: '그 리뷰를 찾지 못했습니다.' };
  var fk = 'rvf_' + cur.id, fails = Number(cache.get(fk) || 0);
  if (fails >= 8) return { ok: false, error: '비밀번호를 여러 번 틀렸습니다. 10분 뒤 다시 시도해 주세요.' };
  if (String(q.pwh || '') !== cur._pwh) { cache.put(fk, String(fails + 1), 600); return { ok: false, error: '비밀번호가 맞지 않습니다.' }; }
  if (q.op === 'check') return { ok: true };
  if (q.op === 'edit') {
    var y = cleanReview_(q.review || {}, cur);
    if (!y.name || y.text.length < 10) return { ok: false, error: '성함과 10자 이상의 리뷰를 써 주세요.' };
    sh.getRange(cur._row, 3).setValue(JSON.stringify(y)); cache.remove('reviews');
    return { ok: true };
  }
  if (q.op === 'del') { sh.deleteRow(cur._row); cache.remove('reviews'); return { ok: true }; }
  return { ok: false, error: '알 수 없는 요청입니다.' };
}
function reviewShow_(id, show) {
  var sh = reviewSheet_(), r = findRow_(sh, 1, id); if (!r) return { ok: false, error: '그 리뷰를 찾지 못했습니다.' };
  sh.getRange(r, 5).setValue(show ? 'Y' : 'N'); CacheService.getScriptCache().remove('reviews');
  return { ok: true };
}
function reviewDelAdmin_(id) {
  var sh = reviewSheet_(), r = findRow_(sh, 1, id); if (!r) return { ok: false, error: '그 리뷰를 찾지 못했습니다.' };
  sh.deleteRow(r); CacheService.getScriptCache().remove('reviews');
  return { ok: true };
}

/* ---------------- 도우미 ---------------- */
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function clean_(s) { return String(s == null ? '' : s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').trim().slice(0, 1000); }
function or_(s) { s = clean_(s); return s || '-'; }
function digits_(s) { return String(s).replace(/[^0-9]/g, ''); }
function safe_(s) { s = clean_(s); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function hex_(b) { return b.map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join(''); }

