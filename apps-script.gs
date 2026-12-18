/**
 * 더그레이스의원 지방분해주사 랜딩페이지 → 구글시트 저장 + 이메일 알림
 * 구글시트 > 확장 프로그램 > Apps Script 에 이 코드를 통째로 붙여넣으세요.
 */

// ▼ 여기만 수정하세요 ▼
const NOTIFY_EMAILS = '';   // 알림 받을 메일 (비워두면 시트 주인 계정으로 발송 / 여러 명이면 쉼표로: 'a@x.com,b@y.com')
const SHEET_NAME    = '상담신청';                // 저장할 시트(탭) 이름. 없으면 자동 생성
const SHEET_ID      = '';                        // 시트와 분리된(독립) 스크립트일 때만: 시트 주소의 /d/ 와 /edit 사이 값
// ▲ 여기만 수정하세요 ▲

const HEADERS = ['접수일시','이름','연락처','성별','고민부위','이전경험','상담방법','마케팅동의','유입경로(UTM)','상담상태','메모'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');

    // 스팸 방지: 사람에게는 안 보이는 칸이 채워져 있으면 무시
    if (d.website) return ok_();
    if (!d.name || !d.phone) return ok_();

    const sheet = getSheet_();
    const utm = d.utm ? Object.keys(d.utm).map(k => k + '=' + d.utm[k]).join('&') : '';
    const row = [
      Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'),
      d.name, d.phone, d.gender,
      join_(d.area), join_(d.history), d.contact,
      d.marketing ? '동의' : '미동의',
      utm, '신규', ''
    ].map(safe_);
    sheet.appendRow(row);
    CacheService.getScriptCache().remove('count');

    MailApp.sendEmail({
      to: NOTIFY_EMAILS || Session.getEffectiveUser().getEmail(),
      subject: `[더그레이스 지방분해주사 상담] ${d.name} / ${join_(d.area)}`,
      htmlBody:
        `<h3>새 상담 신청이 들어왔습니다</h3>
         <table cellpadding="6" style="border-collapse:collapse;font-size:14px">
           <tr><td><b>이름</b></td><td>${esc_(d.name)}</td></tr>
           <tr><td><b>연락처</b></td><td>${esc_(d.phone)}</td></tr>
           <tr><td><b>성별</b></td><td>${esc_(d.gender)}</td></tr>
           <tr><td><b>상담방법</b></td><td>${esc_(d.contact)}</td></tr>
           <tr><td><b>부위</b></td><td>${esc_(join_(d.area))}</td></tr>
           <tr><td><b>이전 경험</b></td><td>${esc_(join_(d.history))}</td></tr>
         </table>
         <p><a href="${ss_().getUrl()}">시트에서 전체 보기</a></p>`
    });

    return ok_();
  } catch (err) {
    console.error(err);
    return ContentService.createTextOutput(JSON.stringify({ok:false})).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

// 랜딩페이지 상단 "최근 총 N명이 상담신청" 숫자용 — 누적 신청 건수만 돌려줌 (개인정보 X)
// 브라우저에서 웹앱 주소를 열면 {"ok":true,"count":N} 이 보이면 정상 작동
function doGet() {
  const cache = CacheService.getScriptCache();
  let count = cache.get('count');
  if (count === null) {
    const sh = getSheet_();
    count = String(Math.max(0, sh.getLastRow() - 1));   // 제목 줄 제외
    cache.put('count', count, 60);                      // 1분 캐시 (방문자 많아도 시트 부담 X)
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true, count: Number(count) }))
    .setMimeType(ContentService.MimeType.JSON);
}

// 설정 후 한 번 실행해서 권한 승인 + 시트/메일 테스트
function 테스트() {
  doPost({ postData: { contents: JSON.stringify({
    name:'테스트', phone:'010-0000-0000', gender:'여성',
    area:['복부'], history:['운동/식단'], contact:'전화', marketing:false, utm:{utm_source:'test'}
  }) } });
}

function getSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1,1,1,HEADERS.length).setFontWeight('bold').setBackground('#f6f1e8');
    sh.setFrozenRows(1);
  }
  return sh;
}
function ss_(){ return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive(); }
function join_(v){ return Array.isArray(v) ? v.join(', ') : (v || ''); }
// 시트 수식으로 해석되지 않도록 (=, +, -, @ 로 시작하는 값 방지) + 010 앞자리 0 유지
function safe_(v){ v = v == null ? '' : String(v).slice(0, 300); return /^[=+\-@0]/.test(v) ? "'" + v : v; }
function esc_(v){ return String(v == null ? '' : v).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c])); }
function ok_(){ return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON); }
