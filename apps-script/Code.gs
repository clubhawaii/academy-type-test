/**
 * 우리 학원 매출 유형 테스트 — 응답 저장 스크립트 (구글 시트에 붙여 넣어 씀)
 * 흐름: 원장님이 8문항을 마치고 학원명·연락처·개인정보 동의를 넣으면 → 「응답」 시트에 한 줄 추가 → 결과 화면
 * 설치 방법은 README.md의 "응답 저장 (구글 시트 연결)" 참고.
 * 이 파일은 공개 저장소에 있으므로 비밀번호·키·연락처를 적지 않는다. 시트는 공개 공유하지 않는다.
 */

var SHEET_NAME = '응답';
var TZ = 'Asia/Seoul';
// 칸 순서는 시트에서 바꿔도 된다(제목으로 찾아 넣음). 제목 글자는 바꾸지 않는다.
var HEADERS = ['접수일시', '학원명', '연락처', '결과 유형', '2순위 유형',
  '지도 학생', '상담·안내 담당', '시간을 많이 쓰는 일', '신규 학부모 흐름', '입시 질문 빈도', '미니앱 사용 경험', '이번 달 우선순위', '이번 주 실행 시간',
  '추천 미니앱', '유형 점수', '유입 경로', '매체', '캠페인', '이전 페이지', '기기', '동의 문구 버전', '응답 ID', '상담 상태', '메모'];
// 테스트 문항 키 → 시트 칸 제목 (index.html의 questions와 같게)
var Q_COLS = { level: '지도 학생', who: '상담·안내 담당', load: '시간을 많이 쓰는 일', 'new': '신규 학부모 흐름',
  ipsi: '입시 질문 빈도', use: '미니앱 사용 경험', priority: '이번 달 우선순위', time: '이번 주 실행 시간' };
var STATUS = ['연락 전', '연락함', '상담 완료', '연락 안 함'];

/** 처음 한 번 실행: 「응답」 시트와 제목 줄을 만든다. 다시 실행해도 있던 칸·자료는 그대로이고 빠진 칸만 덧붙인다. */
function setupSheets() {
  var sh = sheet_();
  if (Session.getScriptTimeZone() !== TZ) {
    SpreadsheetApp.getUi().alert('Apps Script ⚙ 프로젝트 설정 → 시간대를 (GMT+09:00) 서울로 바꿔 주세요. 접수일시가 이 시간대로 찍힙니다.');
  }
  return sh.getName();
}

function sheet_() {
  var ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME, 0);
  var last = sh.getLastColumn();
  var head = last ? sh.getRange(1, 1, 1, last).getValues()[0] : [];
  var added = false;
  HEADERS.forEach(function (h) { if (head.indexOf(h) < 0) { head.push(h); added = true; } });
  if (added) {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#fdeef4');
    sh.setFrozenRows(1);
    var rows = sh.getMaxRows() - 1;
    sh.getRange(2, head.indexOf('연락처') + 1, rows, 1).setNumberFormat('@');
    sh.getRange(2, head.indexOf('접수일시') + 1, rows, 1).setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange(2, head.indexOf('상담 상태') + 1, rows, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).setAllowInvalid(true).build());
  }
  return sh;
}

/** 주소 확인용: 브라우저로 …/exec 를 열면 {"ok":true} 가 보이면 정상 */
function doGet() {
  return json_({ ok: true, service: 'academy-type-test' });
}

function doPost(e) {
  try {
    var d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.website) return json_({ ok: true });            // 자동 입력 로봇(숨은 칸을 채움) — 저장하지 않고 성공처럼 응답
    var academy = text_(d.academy, 50);
    var phone = phone_(d.phone);
    if (!academy) return json_({ ok: false, error: '학원명을 입력해 주세요.' });
    if (!phone) return json_({ ok: false, error: '연락처를 확인해 주세요.' });
    if (d.agree !== true) return json_({ ok: false, error: '개인정보 수집·이용 동의가 필요합니다.' });
    var id = text_(d.id, 60);
    var cache = CacheService.getScriptCache();
    if (id && cache.get('id:' + id)) return json_({ ok: true, dup: true });   // 다시 보낸 같은 응답

    var lock = LockService.getScriptLock();
    try { lock.waitLock(20000); } catch (err) { return json_({ ok: false, error: '요청이 몰려 처리하지 못했습니다. 잠시 후 다시 시도해 주세요.' }); }
    try {
      if (id && cache.get('id:' + id)) return json_({ ok: true, dup: true });
      var sh = sheet_();
      var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
      var a = d.answers || {};
      var v = {
        '접수일시': new Date(), '학원명': academy, '연락처': phone,
        '결과 유형': text_(d.type1, 30), '2순위 유형': text_(d.type2, 30),
        '추천 미니앱': (Array.isArray(d.apps) ? d.apps : []).slice(0, 5).map(function (x) { return text_(x, 80); }).join('\n'),
        '유형 점수': text_(d.scores, 200),
        '유입 경로': text_(d.source, 60), '매체': text_(d.medium, 60), '캠페인': text_(d.campaign, 100),
        '이전 페이지': text_(d.referrer, 300), '기기': text_(d.device, 10),
        '동의 문구 버전': text_(d.consentVersion, 20), '응답 ID': id, '상담 상태': STATUS[0]
      };
      Object.keys(Q_COLS).forEach(function (k) { v[Q_COLS[k]] = text_(a[k], 80); });
      sh.appendRow(head.map(function (h) { return v.hasOwnProperty(h) ? v[h] : ''; }));
      if (id) cache.put('id:' + id, '1', 21600);
    } finally {
      lock.releaseLock();
    }
    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: '저장하지 못했습니다. 잠시 후 다시 시도해 주세요.' });
  }
}

/** 글자 정리: 줄바꿈·제어문자 제거, 길이 제한, 시트 수식으로 읽히지 않게(=, +, -, @ 로 시작하면 앞에 ') */
function text_(v, max) {
  var s = String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, ' ').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

/** 휴대폰·일반전화 → 010-1234-5678 / 02-123-4567 꼴. 맞지 않으면 '' */
function phone_(v) {
  var d = String(v == null ? '' : v).replace(/\D/g, '');
  if (!/^0\d{8,10}$/.test(d)) return '';
  return d.indexOf('02') === 0 ? d.replace(/^(02)(\d{3,4})(\d{4})$/, '$1-$2-$3') : d.replace(/^(0\d{2})(\d{3,4})(\d{4})$/, '$1-$2-$3');
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
