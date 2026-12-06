/**
 * 우리 학원 매출 유형 테스트 — 방문·응답 저장 스크립트 (구글 시트에 붙여 넣어 씀)
 * 방문: 테스트 페이지를 열면 「방문」 시트에 한 줄 (개인정보 없음)
 * 응답: 원장님이 8문항을 마치고 학원명·연락처·개인정보 동의를 넣으면 「응답」 시트에 한 줄 → 결과 화면
 * 설치 방법은 README.md의 "구글 시트 연결" 참고.
 * 이 파일은 공개 저장소에 있으므로 비밀번호·키·연락처를 적지 않는다. 시트는 공개 공유하지 않는다.
 */

var TZ = 'Asia/Seoul';
// 칸 순서는 시트에서 바꿔도 된다(제목으로 찾아 넣음). 제목 글자는 바꾸지 않는다.
var RESP = {
  name: '응답',
  headers: ['접수일시', '학원명', '연락처', '연락 수신 동의', '결과 유형', '2순위 유형',
    '지도 학생', '상담·안내 담당', '시간을 많이 쓰는 일', '신규 학부모 흐름', '입시 질문 빈도', '미니앱 사용 경험', '이번 달 우선순위', '이번 주 실행 시간',
    '추천 미니앱', '유형 점수', '유입 경로', '매체', '캠페인', '이전 페이지', '기기', '브라우저', '동의 문구 버전', '응답 ID', '상담 상태', '메모'],
  text: ['연락처'], time: '접수일시', status: '상담 상태'
};
var VISIT = {
  name: '방문',
  headers: ['접속일시', '페이지', '첫 방문', '방문 횟수', '유입 경로', '매체', '캠페인', '이전 페이지', '기기', '브라우저', '방문자 ID'],
  time: '접속일시'
};
// 테스트 문항 키 → 「응답」 칸 제목 (index.html의 questions와 같게)
var Q_COLS = { level: '지도 학생', who: '상담·안내 담당', load: '시간을 많이 쓰는 일', 'new': '신규 학부모 흐름',
  ipsi: '입시 질문 빈도', use: '미니앱 사용 경험', priority: '이번 달 우선순위', time: '이번 주 실행 시간' };
var STATUS = ['연락 전', '연락함', '상담 완료', '연락 안 함'];

/** 처음 한 번 실행: 「응답」·「방문」 시트와 제목 줄을 만든다. 다시 실행해도 있던 칸·자료는 그대로이고 빠진 칸만 덧붙인다. */
function setupSheets() {
  sheet_(RESP);
  sheet_(VISIT);
  if (Session.getScriptTimeZone() !== TZ) {
    SpreadsheetApp.getUi().alert('Apps Script ⚙ 프로젝트 설정 → 시간대를 (GMT+09:00) 서울로 바꿔 주세요. 접수·접속 일시가 이 시간대로 찍힙니다.');
  }
}

function sheet_(def) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(def.name);
  if (!sh) { ss.setSpreadsheetTimeZone(TZ); sh = ss.insertSheet(def.name); }
  var last = sh.getLastColumn();
  var head = last ? sh.getRange(1, 1, 1, last).getValues()[0] : [];
  var added = false;
  def.headers.forEach(function (h) { if (head.indexOf(h) < 0) { head.push(h); added = true; } });
  if (added) {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#fdeef4');
    sh.setFrozenRows(1);
    var rows = sh.getMaxRows() - 1;
    (def.text || []).forEach(function (h) { sh.getRange(2, head.indexOf(h) + 1, rows, 1).setNumberFormat('@'); });
    sh.getRange(2, head.indexOf(def.time) + 1, rows, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    if (def.status) {
      sh.getRange(2, head.indexOf(def.status) + 1, rows, 1).setDataValidation(
        SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).setAllowInvalid(true).build());
    }
  }
  return sh;
}

/** 칸 제목에 맞춰 한 줄 추가 */
function append_(def, v) {
  var sh = sheet_(def);
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  sh.appendRow(head.map(function (h) { return v.hasOwnProperty(h) ? v[h] : ''; }));
}

/** 주소 확인용: 브라우저로 …/exec 를 열면 {"ok":true} 가 보이면 정상 */
function doGet() {
  return json_({ ok: true, service: 'academy-type-test' });
}

function doPost(e) {
  try {
    var d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.type === 'visit') return json_(visit_(d));
    return json_(response_(d));
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: '저장하지 못했습니다. 잠시 후 다시 시도해 주세요.' });
  }
}

/** 방문 한 건 — 같은 방문(새로고침·재전송)은 한 번만 */
function visit_(d) {
  var id = text_(d.visitId, 60);
  var cache = CacheService.getScriptCache();
  if (!id || cache.get('v:' + id)) return { ok: true, dup: !!id };
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (err) { return { ok: false }; }
  try {
    if (cache.get('v:' + id)) return { ok: true, dup: true };
    append_(VISIT, {
      '접속일시': new Date(), '페이지': text_(d.page, 30),
      '첫 방문': d.first === true ? '첫 방문' : '재방문', '방문 횟수': Math.max(1, Math.min(9999, parseInt(d.count, 10) || 1)),
      '유입 경로': text_(d.source, 60), '매체': text_(d.medium, 60), '캠페인': text_(d.campaign, 100),
      '이전 페이지': text_(d.referrer, 300), '기기': text_(d.device, 10), '브라우저': text_(d.browser, 20),
      '방문자 ID': text_(d.visitor, 60)
    });
    cache.put('v:' + id, '1', 21600);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

/** 응답 한 건 — 입력 검증 후 저장. 같은 응답 ID는 한 번만 */
function response_(d) {
  if (d.website) return { ok: true };            // 자동 입력 로봇(숨은 칸을 채움) — 저장하지 않고 성공처럼 응답
  var academy = text_(d.academy, 50);
  var phone = phone_(d.phone);
  if (!academy) return { ok: false, error: '학원명을 입력해 주세요.' };
  if (!phone) return { ok: false, error: '연락처를 확인해 주세요.' };
  if (d.agree !== true) return { ok: false, error: '개인정보 수집·이용 동의가 필요합니다.' };
  var id = text_(d.id, 60);
  var cache = CacheService.getScriptCache();
  if (id && cache.get('id:' + id)) return { ok: true, dup: true };   // 다시 보낸 같은 응답

  var lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return { ok: false, error: '요청이 몰려 처리하지 못했습니다. 잠시 후 다시 시도해 주세요.' }; }
  try {
    if (id && cache.get('id:' + id)) return { ok: true, dup: true };
    var a = d.answers || {};
    var mkt = d.marketing === true;   // (선택) 미니앱 활용 안내·상담 연락 수신 동의 — 미동의면 연락하지 않는다
    var v = {
      '접수일시': new Date(), '학원명': academy, '연락처': phone, '연락 수신 동의': mkt ? '동의' : '미동의',
      '결과 유형': text_(d.type1, 30), '2순위 유형': text_(d.type2, 30),
      '추천 미니앱': (Array.isArray(d.apps) ? d.apps : []).slice(0, 5).map(function (x) { return text_(x, 80); }).join('\n'),
      '유형 점수': text_(d.scores, 200),
      '유입 경로': text_(d.source, 60), '매체': text_(d.medium, 60), '캠페인': text_(d.campaign, 100),
      '이전 페이지': text_(d.referrer, 300), '기기': text_(d.device, 10), '브라우저': text_(d.browser, 20),
      '동의 문구 버전': text_(d.consentVersion, 20), '응답 ID': id, '상담 상태': mkt ? STATUS[0] : STATUS[3]
    };
    Object.keys(Q_COLS).forEach(function (k) { v[Q_COLS[k]] = text_(a[k], 80); });
    append_(RESP, v);
    if (id) cache.put('id:' + id, '1', 21600);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

/** 글자 정리: 줄바꿈·제어문자 제거, 길이 제한.
 *  앞에 ' 를 붙여 글자 그대로 남기는 경우 — 시트 수식으로 읽힐 값(=, +, -, @ 로 시작)과
 *  숫자·날짜로 바뀔 값(예: 캠페인 "12-08" → 날짜, "0101" → 101) */
function text_(v, max) {
  var s = String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, ' ').trim().slice(0, max);
  return /^[=+\-@]/.test(s) || /^[\d\s.,\/:-]+$/.test(s) ? "'" + s : s;
}

/** 휴대폰·일반전화 → 010-1234-5678 / 02-123-4567 꼴. 맞지 않으면 '' */
function phone_(v) {
  var d = String(v == null ? '' : v).replace(/\D/g, '');
  if (!/^0\d{8,10}$/.test(d)) return '';
  var f = d.indexOf('02') === 0 ? d.replace(/^(02)(\d{3,4})(\d{4})$/, '$1-$2-$3') : d.replace(/^(0\d{2})(\d{3,4})(\d{4})$/, '$1-$2-$3');
  return f.indexOf('-') > 0 ? f : '';   // 자리수가 맞지 않는 번호는 받지 않는다(앞자리 0이 숫자로 지워지는 것도 막음)
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
