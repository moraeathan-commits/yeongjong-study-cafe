/**
 * @OnlyCurrentDoc
 *
 * 영종 스터디카페 지도 - 의견 접수용 Google Apps Script
 * ------------------------------------------------------------------
 * 사이트의 '의견 보내기' 양식이 보낸 내용을 이 스크립트가 연결된
 * 비공개 스프레드시트의 '의견' 시트에 한 줄씩 저장합니다.
 *
 * [설치 방법]
 *  1) 개인 Gmail 계정으로 새 Google 스프레드시트를 만듭니다.
 *  2) 메뉴 [확장 프로그램 → Apps Script]를 열고, 기본 코드를 지운 뒤 이 파일 내용을 붙여 넣고 저장합니다.
 *  3) (선택) 편집기 위쪽 함수 목록에서 setup 을 고르고 [실행] → 권한 승인. '의견' 시트와 머리글이 만들어집니다.
 *  4) [배포 → 새 배포 → 유형: 웹 앱]
 *       - 다음 사용자로 실행: 나
 *       - 액세스 권한이 있는 사용자: 모든 사용자
 *     [배포]를 누르고 나오는 웹 앱 URL(…/exec)을 복사해 data.js 의 FEEDBACK_URL 에 넣습니다.
 *  5) 코드를 고친 뒤에는 [배포 → 배포 관리 → (연필) 수정 → 버전: 새 버전 → 배포]로 올리세요.
 *     '새 배포'를 다시 만들면 URL이 바뀝니다.
 *
 * [보안]
 *  - 이 스크립트는 '새 의견 1건 추가'만 합니다. 기존 의견을 조회·수정·삭제하는 기능은 없습니다.
 *  - 스프레드시트 공유는 '제한됨'으로 두고, 확인할 팀원만 초대하세요.
 *  - 이 파일에는 비밀값이 없습니다. 웹 앱 URL은 공개되어도 저장만 할 수 있습니다.
 */

var SHEET_NAME = '의견';
var HEADERS = ['접수 시각', '의견 유형', '관련 공간 번호', '관련 공간 이름', '상세 내용', '처리 상태', '메모', '접수 ID', '보낸 화면'];
var TYPES = ['정보 수정 요청', '새로운 학습 공간 등록 요청', '사이트 이용 오류', '기능 개선 제안', '기타 의견'];
var MIN_LEN = 10, MAX_LEN = 2000;      // 상세 내용 글자 수
var MIN_ELAPSED_MS = 3000;             // 화면을 연 뒤 이보다 빨리 제출하면 자동 제출로 보고 거부
var RATE_WINDOW_SEC = 600, RATE_MAX = 30;  // 10분에 30건 넘으면 잠시 거부 (전체 기준)
var NOTIFY_EMAIL = '';                 // 새 의견을 메일로 받으려면 주소를 적으세요. 비워 두면 보내지 않음

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var body = e && e.postData && e.postData.contents;
    if (!body || body.length > 20000) return reply_({ ok: false, error: 'invalid' });
    var d;
    try { d = JSON.parse(body); } catch (err) { return reply_({ ok: false, error: 'invalid' }); }
    if (!d || typeof d !== 'object') return reply_({ ok: false, error: 'invalid' });

    // 1) 로봇 차단: 숨김 칸에 값이 있거나 너무 빨리 제출
    if (str_(d.website)) return reply_({ ok: false, error: 'rejected' });
    if (!(Number(d.elapsed) >= MIN_ELAPSED_MS)) return reply_({ ok: false, error: 'too_fast' });

    // 2) 값 검사
    var id = str_(d.id);
    if (!/^[A-Za-z0-9-]{8,64}$/.test(id)) return reply_({ ok: false, error: 'invalid' });
    var type = str_(d.type);
    if (TYPES.indexOf(type) < 0) return reply_({ ok: false, error: 'invalid', field: 'type' });
    var place = str_(d.place);                       // '', 'none', 'etc', 또는 숫자 문자열
    if (!/^(|none|etc|\d{1,3})$/.test(place)) return reply_({ ok: false, error: 'invalid', field: 'place' });
    if (type === '정보 수정 요청' && (place === '' || place === 'none')) return reply_({ ok: false, error: 'invalid', field: 'place' });
    var placeName = clean_(d.placeName).slice(0, 80);
    var message = clean_(d.message);
    if (message.length < MIN_LEN || message.length > MAX_LEN) return reply_({ ok: false, error: 'invalid', field: 'message' });
    var view = clean_(d.page).slice(0, 200);

    lock.waitLock(10000);
    var cache = CacheService.getScriptCache();

    // 3) 같은 접수 ID(재시도) 또는 방금 저장한 같은 내용이면 다시 저장하지 않음
    var msgKey = 'msg:' + digest_(type + '|' + place + '|' + message);
    if (cache.get('id:' + id) || cache.get(msgKey)) return reply_({ ok: true, duplicate: true });

    // 4) 전체 제출 속도 제한
    var rateKey = 'rate:' + Math.floor(Date.now() / 1000 / RATE_WINDOW_SEC);
    var count = Number(cache.get(rateKey) || 0);
    if (count >= RATE_MAX) return reply_({ ok: false, error: 'busy' });

    // 5) 저장
    var sh = sheet_();
    sh.appendRow([
      new Date(),
      safe_(type),
      place === 'none' ? '해당 없음' : place === 'etc' ? '기타' : safe_(place),
      safe_(placeName),
      safe_(message),
      '미확인',
      '',
      safe_(id),
      safe_(view)
    ]);
    SpreadsheetApp.flush();

    cache.put('id:' + id, '1', 21600);
    cache.put(msgKey, '1', 600);
    cache.put(rateKey, String(count + 1), RATE_WINDOW_SEC);

    if (NOTIFY_EMAIL) {
      try {
        MailApp.sendEmail(NOTIFY_EMAIL, '[영종 스터디카페] 새 의견: ' + type,
          type + (placeName ? ' / ' + placeName : '') + '\n\n' + message);
      } catch (mailErr) { /* 메일 실패는 저장 결과에 영향 없음 */ }
    }
    return reply_({ ok: true });
  } catch (err) {
    console.error(err);
    return reply_({ ok: false, error: 'server' });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

// 배포 확인용. 의견 내용은 돌려주지 않습니다.
function doGet() {
  return reply_({ ok: true, service: 'yeongjong-feedback' });
}

// 편집기에서 한 번 실행하면 시트와 머리글을 미리 만들어 둡니다.
function setup() {
  sheet_();
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sh.setColumnWidth(5, 420);
  }
  return sh;
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function str_(v) { return typeof v === 'string' ? v.trim() : (typeof v === 'number' ? String(v) : ''); }

// 줄바꿈·탭을 뺀 제어 문자 제거
function clean_(v) { return str_(v).replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, ''); }

// 시트에서 수식으로 실행되지 않도록 = + - @ 로 시작하면 앞에 ' 를 붙임
function safe_(v) {
  var s = String(v == null ? '' : v);
  return /^[=+\-@\t\r\n]/.test(s) ? "'" + s : s;
}

function digest_(s) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8));
}
