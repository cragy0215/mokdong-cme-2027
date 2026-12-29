/**
 * 2027 제3회 이대목동병원 정형외과 개원의 연수강좌 — 온라인 사전등록 백엔드
 * Google Apps Script Web App (doGet = health check, doPost = 사전등록 접수)
 */

// ── 설정 ──────────────────────────────────────────────
var CONFIG = {
  SPREADSHEET_ID: '1G6lFD8qr7rgR6F56ApdKk0My1RIRAA4Y_BU8CNjvPag',
  SHEET_NAME: '사전등록',
  TIMEZONE: 'Asia/Seoul',
  FEE_SPECIALIST: 50000,   // 전문의 사전등록비
  FEE_ONSITE: 60000,       // 현장등록비 (안내용)
  EVENT_NAME: '2027년 제3회 이대목동병원 정형외과 개원의 연수강좌',
  // 이메일 자동 발송은 사용하지 않습니다. 필요할 때 병원 메일로 켤 수 있도록 설정만 남겨 둡니다.
  SEND_EMAIL: false,
  NOTIFY_TO: 'mokdong.eumc.os@gmail.com',
  SENDER_NAME: '이대목동병원 정형외과 연수강좌'
};

var CATEGORIES = ['전문의', '전공의', '군의관', '간호사'];
var PARTNER_YES = '예';
var PARTNER_NO = '아니오';

function doGet(e) {
  var body = {
    ok: true,
    service: 'mokdong-cme-2027-registration',
    event: CONFIG.EVENT_NAME,
    time: formatNow(),
    actions: ['POST JSON to register']
  };
  return jsonOut_(body);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (err) {
    return jsonOut_({ ok: false, error: 'busy', message: '잠시 후 다시 시도해 주세요.' });
  }
  try {
    var payload = parsePayload_(e);
    if (!payload) return jsonOut_({ ok: false, error: 'invalid_body' });

    var name = clean_(payload.name, 50);
    var license = clean_(payload.license, 30);
    var affiliation = clean_(payload.affiliation, 120);
    var category = clean_(payload.category, 10);
    var partner = clean_(payload.partner, 10);
    var phone = clean_(payload.phone, 30);
    var email = clean_(payload.email, 120);
    var depositor = clean_(payload.depositor, 50);
    var request = clean_(payload.request, 500, true);
    var agreed = payload.agreed === true || payload.agreed === 'true' || payload.agreed === '동의';

    var errors = [];
    if (!name) errors.push('성명');
    if (!affiliation) errors.push('소속');
    if (CATEGORIES.indexOf(category) === -1) errors.push('구분');
    if (partner !== PARTNER_YES && partner !== PARTNER_NO) errors.push('협력병원 여부');
    if (!phone) errors.push('연락처');
    if (!agreed) errors.push('개인정보 수집 및 이용 동의');
    if (category !== '간호사' && !license) errors.push('의사면허번호');
    if (errors.length) {
      return jsonOut_({ ok: false, error: 'validation', missing: errors });
    }

    var isFee = (category === '전문의' && partner === PARTNER_NO);
    var fee = isFee ? CONFIG.FEE_SPECIALIST : 0;
    var payStatus = isFee ? '확인대기' : '면제';
    if (!isFee) depositor = '';

    var row = [
      formatNow(), name, license, affiliation, category, partner, fee,
      depositor, phone, email, request, payStatus
    ];
    // 사용자가 넣은 값이 수식으로 해석되지 않게 앞에 작은따옴표를 붙임
    row = row.map(function (v) {
      if (typeof v === 'string' && /^[=+\-@]/.test(v)) return "'" + v;
      return v;
    });

    var ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    var sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
    if (!sheet) throw new Error('sheet not found: ' + CONFIG.SHEET_NAME);
    sheet.insertRowsAfter(1, 1);      // 항상 2행(최신순 맨 위)에 삽입
    sheet.getRange(2, 3).setNumberFormat('@');   // 의사면허번호: 앞자리 0 유지(문자열 저장)
    sheet.getRange(2, 9).setNumberFormat('@');   // 연락처: 숫자 자동변환 방지(문자열 저장)
    sheet.getRange(2, 1, 1, row.length).setValues([row]);

    if (CONFIG.SEND_EMAIL && CONFIG.NOTIFY_TO) {
      // 필요 시 병원 메일로 켜는 알림 (현재는 꺼 둠)
      // MailApp.sendEmail(CONFIG.NOTIFY_TO, '[' + CONFIG.EVENT_NAME + '] 새 사전등록 - ' + name, JSON.stringify(row));
    }

    return jsonOut_({
      ok: true,
      fee: fee,
      paymentStatus: payStatus,
      bankAccount: isFee ? '기업은행 010-2312-2044 (예금주: 이영)' : '',
      receivedAt: row[0]
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: 'server_error', message: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function formatNow() {
  var ts = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy. M. d. a h:mm:ss');
  return ts.replace('AM', '오전').replace('PM', '오후');
}

function parsePayload_(e) {
  if (!e || !e.postData || !e.postData.contents) return null;
  try { return JSON.parse(e.postData.contents); } catch (err) { return null; }
}

function clean_(value, maxLen, allowNewline) {
  if (value === null || value === undefined) return '';
  var s = String(value).trim();
  if (!allowNewline) s = s.replace(/[\r\n\t]+/g, ' ');
  s = s.replace(/[\u0000-\u001F\u007F]/g, ' ').trim();
  return s.slice(0, maxLen);
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
