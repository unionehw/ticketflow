/**
 * TicketFlow — 행사 예매 · 입금 관리 자동화
 * Google Apps Script (구글폼 응답이 연결된 스프레드시트에 바인딩해서 사용)
 *
 * 시트 구조
 *  - 설문지 응답 시트1 : 구글폼 원본 (절대 수정하지 않음)
 *  - 예매             : TicketFlow가 관리하는 예매 원장 (입금/발송 상태 포함)
 *  - 설정             : 행사별 설정값 (행사명, 가격, 메일 템플릿, 폼 항목 매핑)
 *  - 발송로그          : 모든 메일 발송 이력
 */

const SHEETS = { SETTINGS: '설정', BOOKINGS: '예매', LOG: '발송로그' };

const BOOKING_HEADERS = ['예매ID', '신청일시', '이름', '이메일', '연락처', '수량', '금액', '입금자명',
  '입금상태', '입금확인일시', '메일상태', '메일발송일시', '메모', '원본응답행',
  '동행자', '입장토큰', '입장인원', '입장일시'];
const C = { ID: 1, CREATED: 2, NAME: 3, EMAIL: 4, PHONE: 5, QTY: 6, AMOUNT: 7, DEPOSITOR: 8,
  PAY: 9, PAID_AT: 10, MAIL: 11, MAILED_AT: 12, MEMO: 13, SRC: 14,
  COMPANION: 15, TOKEN: 16, ENTERED: 17, ENTERED_AT: 18 };
const LOG_HEADERS = ['일시', '예매ID', '수신자', '유형', '결과', '상세'];

const PAY = { UNPAID: '미입금', PAID: '입금완료', CANCELED: '취소' };
const MAIL = { NONE: '미발송', SENT: '발송완료', FAILED: '발송실패', MANUAL: '문자안내' };
const DONE_MAIL = [MAIL.SENT, MAIL.MANUAL]; // 안내가 끝난 상태
const TZ = 'Asia/Seoul';

const DEFAULT_SETTINGS = [
  ['행사명', 'Extreme Songknot', '메일·대시보드에 표시되는 이름'],
  ['행사일자', '2026-12-19', 'YYYY-MM-DD'],
  ['행사장소', 'BENDER LIVEHOUSE', ''],
  ['사전예매가격', 4000, '원, 숫자만'],
  ['현장예매가격', 5000, '원, 숫자만 (대시보드 참고용)'],
  ['사전예매마감일', '2026-12-18', 'YYYY-MM-DD'],
  ['입금계좌', '', '예: 카카오뱅크 3333-00-0000000 (예금주)'],
  ['발신자이름', '노래매듭', '메일 보낸사람 표시 이름'],
  ['관리자이메일', '', '쉼표로 구분. 비워두면 웹앱 배포 접근 설정으로만 제한'],
  ['입금확인시자동발송', 'Y', 'Y: 입금 체크 즉시 확정 메일 발송 / N: 수동 발송'],
  ['신청접수메일발송', 'N', 'Y: 폼 제출 직후 입금 안내 메일 발송'],
  ['확정메일제목', '[{행사명}] 사전예매가 확정되었습니다', '사용 가능 변수는 README 참고'],
  ['확정메일본문',
    '안녕하세요, {행사명}입니다.\n\n{예매자명}님의 사전예매가 확정되었습니다.\n\n' +
    '· 예매번호: {예매번호}\n· 입금 금액: {금액}원\n· 공연 일자: {행사일자}\n· 장소: {행사장소}\n\n' +
    '입장 시 아래 QR 코드를 보여주세요. QR 1개로 1명 입장할 수 있어요. (캡처해 두시면 편해요)\n공연장에서 뵙겠습니다!', ''],
  ['접수메일제목', '[{행사명}] 예매 신청이 접수되었습니다', ''],
  ['접수메일본문',
    '안녕하세요, {행사명}입니다.\n\n{예매자명}님의 예매 신청이 접수되었습니다.\n\n' +
    '아래 계좌로 {금액}원을 입금해 주시면 확인 후 확정 메일을 보내드립니다.\n' +
    '· 입금계좌: {입금계좌}\n· 입금 기한: {사전예매마감일}\n\n감사합니다.', ''],
  ['문자안내문구',
    '[{행사명}] {예매자명}님 사전예매가 확정되었습니다. 12/19(토) {행사장소}에서 뵙겠습니다!',
    '이메일이 없는 예매자에게 직접 보낼 문자 문구 (대시보드에서 복사)'],
  ['폼항목_이름', '이름', '폼 질문 제목 (일부만 같아도 인식)'],
  ['폼항목_이메일', '이메일', '폼 설정의 "이메일 주소 수집"을 켜면 "이메일 주소" 열이 자동 인식됨'],
  ['폼항목_연락처', '전화번호', ''],
  ['폼항목_수량', '', '비우면 1인 1매. 여러 매 예매를 받을 때만 수량 질문 제목 입력'],
  ['폼항목_입금자명', '', '비우면 예매자 이름을 입금자명으로 사용'],
  ['폼항목_동행자', '', '비우면 사용 안 함. 여러 매 예매 시 동행자 질문 제목 입력'],
  ['확정메일QR포함', 'Y', 'Y: 확정 메일에 입장용 QR 코드 포함'],
  ['웹앱주소', '', '비우면 배포된 웹앱 주소 자동 사용 (QR이 가리키는 주소)'],
  ['응답시트이름', '', '비우면 "설문지 응답"/"Form Responses"로 시작하는 시트 자동 탐색'],
];

/* ───────────────────────── 메뉴 & 초기 설정 ───────────────────────── */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('TicketFlow')
    .addItem('① 초기 설정 (시트 생성)', 'setup')
    .addItem('② 폼 제출 트리거 설치', 'installTrigger')
    .addItem('③ 기존 응답 가져오기', 'importExistingResponses')
    .addSeparator()
    .addItem('폼 항목 매핑 확인', 'checkMapping')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  const settings = ensureSheet_(ss, SHEETS.SETTINGS, ['항목', '값', '설명']);
  if (settings.getLastRow() < 2) {
    settings.getRange(2, 1, DEFAULT_SETTINGS.length, 3).setValues(DEFAULT_SETTINGS);
  } else {
    // 새 버전에서 추가된 설정 항목만 보충
    const keys = settings.getRange(2, 1, settings.getLastRow() - 1, 1).getValues().map(r => String(r[0]));
    DEFAULT_SETTINGS.filter(r => keys.indexOf(r[0]) < 0).forEach(r => settings.appendRow(r));
  }
  settings.getRange('B:B').setNumberFormat('@'); // 날짜 자동 변환 방지
  settings.setColumnWidth(1, 160).setColumnWidth(2, 420).setColumnWidth(3, 320);
  settings.getRange('B2:B').setWrap(true);

  const bookings = ensureSheet_(ss, SHEETS.BOOKINGS, BOOKING_HEADERS);
  if (bookings.getLastColumn() < BOOKING_HEADERS.length) { // 이전 버전 시트 → 새 열 추가
    bookings.getRange(1, 1, 1, BOOKING_HEADERS.length).setValues([BOOKING_HEADERS]).setFontWeight('bold').setBackground('#f1f3f4');
  }
  bookings.getRange('E:E').setNumberFormat('@'); // 연락처 앞자리 0 보존
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList([PAY.UNPAID, PAY.PAID, PAY.CANCELED], true).build();
  bookings.getRange(2, C.PAY, 1000, 1).setDataValidation(rule);

  ensureSheet_(ss, SHEETS.LOG, LOG_HEADERS);
  SpreadsheetApp.getActive().toast('시트가 준비되었습니다. 설정 시트에서 행사 정보와 폼 항목 이름을 확인하세요.', 'TicketFlow', 8);
}

function installTrigger() {
  const ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'onFormSubmitHandler')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onFormSubmitHandler').forSpreadsheet(ss).onFormSubmit().create();
  ss.toast('폼 제출 시 자동으로 예매 시트에 등록됩니다.', 'TicketFlow', 6);
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#f1f3f4');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ───────────────────────── 설정 ───────────────────────── */

function getSettings_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.SETTINGS);
  if (!sh) throw new Error('설정 시트가 없습니다. TicketFlow > ① 초기 설정을 먼저 실행하세요.');
  const out = {};
  DEFAULT_SETTINGS.forEach(r => out[r[0]] = r[1]);
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(([k, v]) => {
    if (!k) return;
    out[String(k).trim()] = v instanceof Date ? fmtDate_(v, 'yyyy-MM-dd') : v;
  });
  return out;
}

function saveSettings_(obj) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.SETTINGS);
  const n = sh.getLastRow() - 1;
  const rows = n > 0 ? sh.getRange(2, 1, n, 2).getValues() : [];
  Object.keys(obj).forEach(k => {
    const i = rows.findIndex(r => String(r[0]).trim() === k);
    if (i >= 0) sh.getRange(i + 2, 2).setValue(obj[k]);
    else sh.appendRow([k, obj[k], '']);
  });
}

/* ───────────────────────── 폼 응답 → 예매 시트 ───────────────────────── */

function onFormSubmitHandler(e) {
  const created = withLock_(() => syncResponses_());
  const s = getSettings_();
  if (yes_(s['신청접수메일발송'])) {
    created.forEach(id => {
      try { sendMail_(id, 'RECEIPT', {}); } catch (err) { console.error(err); }
    });
  }
}

function importExistingResponses() {
  const created = withLock_(() => syncResponses_());
  SpreadsheetApp.getActive().toast(`${created.length}건을 새로 가져왔습니다. (이미 가져온 응답은 건너뜀)`, 'TicketFlow', 6);
}

function getResponseSheet_(s) {
  const ss = SpreadsheetApp.getActive();
  if (s['응답시트이름']) {
    const sh = ss.getSheetByName(String(s['응답시트이름']));
    if (!sh) throw new Error(`응답 시트 "${s['응답시트이름']}"를 찾을 수 없습니다.`);
    return sh;
  }
  const sh = ss.getSheets().find(x => /^(설문지 응답|Form Responses|Form_Responses)/i.test(x.getName()));
  if (!sh) throw new Error('폼 응답 시트를 찾지 못했습니다. 설정의 "응답시트이름"을 입력하세요.');
  return sh;
}

/** 폼 질문 제목 → 열 인덱스 매핑. 정확히 일치를 먼저, 그다음 포함 관계로 찾음 */
function mapColumns_(headers, s) {
  const fields = { name: s['폼항목_이름'], email: s['폼항목_이메일'], phone: s['폼항목_연락처'],
    qty: s['폼항목_수량'], depositor: s['폼항목_입금자명'], companion: s['폼항목_동행자'] };
  const norm = x => String(x || '').replace(/\s+/g, '').toLowerCase();
  const H = headers.map(norm);
  const used = new Set([0]); // 0열은 타임스탬프
  const map = {};
  Object.keys(fields).forEach(f => {
    const i = H.findIndex((h, idx) => !used.has(idx) && fields[f] && h === norm(fields[f]));
    if (i >= 0) { map[f] = i; used.add(i); }
  });
  // 긴 키워드부터 포함 매칭 (예: "입금자 이름"이 "이름"에 먼저 잡히지 않도록)
  Object.keys(fields).filter(f => map[f] === undefined && fields[f])
    .sort((a, b) => norm(fields[b]).length - norm(fields[a]).length)
    .forEach(f => {
      const key = norm(fields[f]);
      const i = H.findIndex((h, idx) => !used.has(idx) && h.indexOf(key) >= 0);
      if (i >= 0) { map[f] = i; used.add(i); }
    });
  return map;
}

function checkMapping() {
  const s = getSettings_();
  const sh = getResponseSheet_(s);
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const map = mapColumns_(headers, s);
  const label = { name: '이름', email: '이메일', qty: '수량', companion: '동행자', depositor: '입금자명', phone: '연락처' };
  const key = { name: '폼항목_이름', email: '폼항목_이메일', qty: '폼항목_수량', companion: '폼항목_동행자', depositor: '폼항목_입금자명', phone: '폼항목_연락처' };
  const unused = { qty: '사용 안 함 (1인 1매)', companion: '사용 안 함', depositor: '사용 안 함 (이름으로 대조)', phone: '사용 안 함' };
  const lines = Object.keys(label).map(f =>
    `${label[f]} → ${map[f] !== undefined ? '"' + headers[map[f]] + '"'
      : !String(s[key[f]] || '').trim() && unused[f] ? unused[f] : '❌ 못 찾음'}`);
  SpreadsheetApp.getUi().alert('폼 항목 매핑 결과\n\n' + lines.join('\n') +
    '\n\n❌ 항목은 설정 시트의 폼항목_* 값을 실제 질문 제목으로 바꿔주세요.\n(이름·이메일은 꼭 필요하고, 나머지는 비워두면 사용하지 않습니다)');
}

/** 아직 가져오지 않은 응답 행만 예매 시트에 추가 (여러 번 실행해도 중복 없음) */
function syncResponses_() {
  const s = getSettings_();
  const resp = getResponseSheet_(s);
  const data = resp.getDataRange().getValues();
  if (data.length < 2) return [];
  const map = mapColumns_(data[0], s);
  const bk = SpreadsheetApp.getActive().getSheetByName(SHEETS.BOOKINGS);
  const lastRow = bk.getLastRow();
  const imported = new Set(lastRow > 1
    ? bk.getRange(2, C.SRC, lastRow - 1, 1).getValues().map(r => Number(r[0])) : []);
  const price = toNum_(s['사전예매가격']);
  const rows = [], ids = [];
  const pick = (r, f) => map[f] !== undefined ? String(r[map[f]] == null ? '' : r[map[f]]).trim() : '';

  for (let i = 1; i < data.length; i++) {
    const srcRow = i + 1;
    const r = data[i];
    if (imported.has(srcRow) || !r[0]) continue;
    const qty = Math.max(1, parseInt(String(pick(r, 'qty')).replace(/[^0-9]/g, ''), 10) || 1);
    const id = 'TF-' + String(srcRow - 1).padStart(4, '0');
    rows.push([id, r[0] instanceof Date ? r[0] : new Date(r[0]), pick(r, 'name'), pick(r, 'email'),
      normPhone_(pick(r, 'phone')), qty, qty * price, pick(r, 'depositor') || pick(r, 'name'),
      PAY.UNPAID, '', MAIL.NONE, '', '', srcRow, pick(r, 'companion'), newToken_(), 0, '']);
    ids.push(id);
  }
  if (rows.length) {
    bk.getRange(bk.getLastRow() + 1, 1, rows.length, BOOKING_HEADERS.length).setValues(rows);
  }
  ensureTokens_(bk);
  return ids;
}

function newToken_() { return Utilities.getUuid().replace(/-/g, ''); }

/** 이전 버전에서 만든 예매에 입장 토큰이 없으면 채움 */
function ensureTokens_(bk) {
  const n = bk.getLastRow() - 1;
  if (n < 1) return;
  const rng = bk.getRange(2, C.TOKEN, n, 1), vals = rng.getValues();
  let changed = false;
  vals.forEach(r => { if (!r[0]) { r[0] = newToken_(); changed = true; } });
  if (changed) rng.setValues(vals);
}

/* ───────────────────────── 예매 데이터 ───────────────────────── */

function readBookings_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.BOOKINGS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, BOOKING_HEADERS.length).getValues()
    .map((r, i) => rowToBooking_(r, i + 2))
    .filter(b => b.id);
}

function rowToBooking_(r, row) {
  return {
    row, id: String(r[C.ID - 1]), createdAt: fmtDate_(r[C.CREATED - 1]), name: String(r[C.NAME - 1]),
    email: String(r[C.EMAIL - 1]), phone: String(r[C.PHONE - 1]), qty: toNum_(r[C.QTY - 1]),
    amount: toNum_(r[C.AMOUNT - 1]), depositor: String(r[C.DEPOSITOR - 1]),
    pay: String(r[C.PAY - 1] || PAY.UNPAID), paidAt: fmtDate_(r[C.PAID_AT - 1]),
    mail: String(r[C.MAIL - 1] || MAIL.NONE), mailedAt: fmtDate_(r[C.MAILED_AT - 1]),
    memo: String(r[C.MEMO - 1] || ''), companion: String(r[C.COMPANION - 1] || ''),
    entered: toNum_(r[C.ENTERED - 1]), enteredAt: fmtDate_(r[C.ENTERED_AT - 1]),
  }; // 토큰은 화면으로 보내지 않음 (QR 위조 방지)
}

function findBooking_(id) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.BOOKINGS);
  const ids = sh.getRange(2, C.ID, Math.max(1, sh.getLastRow() - 1), 1).getValues();
  const i = ids.findIndex(r => String(r[0]) === String(id));
  if (i < 0) throw new Error('예매를 찾을 수 없습니다: ' + id);
  const row = i + 2;
  const values = sh.getRange(row, 1, 1, BOOKING_HEADERS.length).getValues()[0];
  return { sh, row, b: rowToBooking_(values, row) };
}

function computeStats_(list) {
  const active = list.filter(b => b.pay !== PAY.CANCELED);
  const paid = active.filter(b => b.pay === PAY.PAID);
  const sum = (arr, k) => arr.reduce((a, b) => a + (b[k] || 0), 0);
  const totalQty = sum(active, 'qty'), paidQty = sum(paid, 'qty');
  return {
    bookings: active.length, totalQty, paidQty, unpaidQty: totalQty - paidQty,
    revenue: sum(paid, 'amount'), expected: sum(active, 'amount'),
    rate: totalQty ? Math.round(paidQty / totalQty * 100) : 0,
    mailPending: paid.filter(b => DONE_MAIL.indexOf(b.mail) < 0).length,
    canceled: list.length - active.length,
    enteredQty: sum(paid, 'entered'),
  };
}

/* ───────────────────────── 메일 발송 (중복 방지) ───────────────────────── */

function render_(tpl, b, s) {
  const vars = {
    '행사명': s['행사명'], '행사일자': s['행사일자'], '행사장소': s['행사장소'], '입금계좌': s['입금계좌'],
    '사전예매마감일': s['사전예매마감일'], '예매자명': b.name, '수량': b.qty,
    '금액': Number(b.amount).toLocaleString('ko-KR'), '예매번호': b.id, '입금자명': b.depositor, '동행자': b.companion,
  };
  return String(tpl || '').replace(/\{([^}]+)\}/g, (m, k) => vars[k] !== undefined ? vars[k] : m);
}

/**
 * type: 'CONFIRM'(확정) | 'RECEIPT'(접수 안내)
 * 확정 메일은 메일상태가 '발송완료'이면 force 없이는 다시 보내지 않음
 * → 버튼 연타, 자동/수동 동시 실행, 체크 해제 후 재체크에도 1회만 발송
 */
function sendMail_(id, type, opts) {
  const s = getSettings_();
  const { sh, row, b } = findBooking_(id);
  const isConfirm = type === 'CONFIRM';
  if (isConfirm && b.pay !== PAY.PAID) throw new Error('입금완료 상태에서만 확정 메일을 보낼 수 있습니다.');
  if (isConfirm && b.mail === MAIL.SENT && !opts.force) return { skipped: true, reason: '이미 발송됨' };
  if (!validEmail_(b.email)) {
    if (isConfirm) sh.getRange(row, C.MAIL).setValue(MAIL.FAILED);
    log_(id, b.email, type, '실패', '이메일 주소 형식 오류');
    throw new Error(`${b.name}님의 이메일 주소가 올바르지 않습니다: "${b.email}"`);
  }
  const subject = render_(s[isConfirm ? '확정메일제목' : '접수메일제목'], b, s);
  const body = render_(s[isConfirm ? '확정메일본문' : '접수메일본문'], b, s);
  const msg = { to: b.email, subject, body, name: s['발신자이름'] || s['행사명'] };
  if (isConfirm && yes_(s['확정메일QR포함'])) Object.assign(msg, buildQrMail_(b, body, s, sh, row));
  try {
    MailApp.sendEmail(msg);
  } catch (err) {
    if (isConfirm) sh.getRange(row, C.MAIL).setValue(MAIL.FAILED);
    log_(id, b.email, type, '실패', err.message);
    throw err;
  }
  if (isConfirm) sh.getRange(row, C.MAIL, 1, 2).setValues([[MAIL.SENT, new Date()]]);
  log_(id, b.email, isConfirm ? (opts.force ? '확정(재발송)' : '확정') : '접수안내', '성공', subject);
  return { sent: true };
}

/** 확정 메일 HTML + 인라인 QR 이미지 */
function buildQrMail_(b, body, s, sh, row) {
  const token = sh.getRange(row, C.TOKEN).getValue() || newToken_();
  sh.getRange(row, C.TOKEN).setValue(token);
  const url = checkinUrl_(s) + '?t=' + token;
  const blob = qrBlob_(url);
  const esc = x => String(x).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  // 메일 앱 호환을 위해 table + 인라인 스타일로 만든 티켓 카드 (웹폰트 없이 시스템 글꼴)
  const font = 'Apple SD Gothic Neo,Malgun Gothic,Noto Sans KR,sans-serif';
  const admit = b.qty > 1 ? `이 QR로 ${b.qty}명까지 입장할 수 있어요.` : '이 QR로 1명 입장할 수 있어요.';
  const html =
    `<div style="font-family:${font};font-size:15px;line-height:1.7;color:#141833;max-width:440px">` +
    esc(body).replace(/\n/g, '<br>') +
    '<table role="presentation" cellpadding="0" cellspacing="0" width="100%" style="margin-top:28px;border-collapse:separate;' +
      'border:2px solid #141833;border-radius:16px;overflow:hidden;max-width:420px">' +
    '<tr><td style="background:#141833;padding:20px 22px 18px;color:#ffffff">' +
      '<div style="display:inline-block;background:#FFD60A;color:#141833;font-size:12px;font-weight:700;padding:2px 10px;border-radius:99px">입장권</div>' +
      `<div style="font-size:24px;font-weight:800;line-height:1.25;margin-top:10px;letter-spacing:-.01em">${esc(s['행사명'])}</div>` +
      `<div style="font-size:14px;color:#C9CCE0;margin-top:4px">${esc(s['행사일자'])}<br>${esc(s['행사장소'])}</div>` +
    '</td></tr>' +
    '<tr><td style="padding:0 18px"><div style="border-top:2px dashed #C9CCE0;height:0;line-height:0;font-size:0">&nbsp;</div></td></tr>' +
    '<tr><td style="padding:18px 22px 22px;text-align:center;background:#ffffff">' +
      (blob ? '<img src="cid:qr" width="220" height="220" style="display:block;margin:0 auto" alt="입장 QR">'
            : '<p style="color:#E5383B;margin:0">QR 이미지를 만들지 못했어요. 현장에서 성함을 말씀해 주세요.</p>') +
      `<div style="font-size:20px;font-weight:800;margin-top:12px">${esc(b.name)}</div>` +
      `<div style="font-size:13px;color:#5F6478">예매번호 ${esc(b.id)}</div>` +
      `<div style="font-size:12px;color:#5F6478;margin-top:10px">${admit} 다른 사람과 공유하지 마세요.</div>` +
    '</td></tr></table></div>';
  return blob ? { htmlBody: html, inlineImages: { qr: blob } } : { htmlBody: html };
}

function checkinUrl_(s) {
  const u = String(s['웹앱주소'] || '').trim() || ScriptApp.getService().getUrl();
  if (!u) throw new Error('웹앱이 아직 배포되지 않았습니다. 배포 → 새 배포 → 웹 앱 후 다시 시도하세요.');
  return u.replace(/\?.*$/, '');
}

/** QR 이미지 생성 (외부 QR API. URL 속 토큰만 전달되고 개인정보는 보내지 않음) */
function qrBlob_(text) {
  const apis = [
    'https://quickchart.io/qr?size=480&margin=2&ecLevel=M&text=',
    'https://api.qrserver.com/v1/create-qr-code/?size=480x480&margin=8&data=',
  ];
  for (const base of apis) {
    try {
      const res = UrlFetchApp.fetch(base + encodeURIComponent(text), { muteHttpExceptions: true });
      if (res.getResponseCode() === 200) return res.getBlob().setName('qr.png');
    } catch (err) { console.warn(err); }
  }
  return null;
}

function log_(id, to, type, result, detail) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.LOG);
  const label = { CONFIRM: '확정', RECEIPT: '접수안내' }[type] || type;
  sh.appendRow([new Date(), id, to, label, result, detail]);
}

function readLogs_(limit) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.LOG);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = Math.min(limit, sh.getLastRow() - 1);
  return sh.getRange(sh.getLastRow() - n + 1, 1, n, LOG_HEADERS.length).getValues().reverse()
    .map(r => ({ at: fmtDate_(r[0]), id: r[1], to: r[2], type: r[3], result: r[4], detail: r[5] }));
}

/* ───────────────────────── 웹앱 (관리자 대시보드) ───────────────────────── */

function doGet(e) {
  const token = e && e.parameter && e.parameter.t;
  if (token) { // QR 스캔 → 입장 체크 화면
    const t = HtmlService.createTemplateFromFile('Checkin');
    t.token = String(token).replace(/[^a-zA-Z0-9]/g, '');
    t.dashUrl = ScriptApp.getService().getUrl() || '';
    return t.evaluate().setTitle('입장 체크').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('TicketFlow 관리자')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ───────────────────────── 입장 체크 ───────────────────────── */

function findByToken_(token) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.BOOKINGS);
  const n = sh.getLastRow() - 1;
  if (!token || n < 1) return null;
  const toks = sh.getRange(2, C.TOKEN, n, 1).getValues();
  const i = toks.findIndex(r => String(r[0]) === String(token));
  if (i < 0) return null;
  const row = i + 2;
  return { sh, row, b: rowToBooking_(sh.getRange(row, 1, 1, BOOKING_HEADERS.length).getValues()[0], row) };
}

function entrySummary_() {
  const st = computeStats_(readBookings_());
  return { entered: st.enteredQty, total: st.paidQty };
}

/** QR 스캔 시 예매 정보 조회 */
function apiCheckinInfo(token) {
  return api_(() => {
    const f = findByToken_(token);
    return { booking: f ? f.b : null, summary: entrySummary_(), event: getSettings_()['행사명'] };
  });
}

/**
 * 입장 처리. ref는 토큰(QR) 또는 예매ID(이름 검색), count는 이번에 들어오는 인원
 * 수량을 넘으면 거부 → 같은 QR 재사용·캡처 공유 방지
 */
function apiCheckin(ref, count, byId) {
  return api_(() => {
    const f = byId ? findBooking_(ref) : findByToken_(ref);
    if (!f) throw new Error('유효하지 않은 티켓입니다.');
    const { sh, row, b } = f;
    if (b.pay === PAY.CANCELED) throw new Error('취소된 예매입니다.');
    if (b.pay !== PAY.PAID) throw new Error('입금 확인이 안 된 예매입니다. 관리자에게 확인하세요.');
    const left = b.qty - b.entered;
    const n = Math.max(1, Math.floor(Number(count) || 1));
    if (left <= 0) throw new Error(`이미 ${b.qty}명 모두 입장했습니다 (${b.enteredAt}).`);
    if (n > left) throw new Error(`남은 입장 인원은 ${left}명입니다.`);
    sh.getRange(row, C.ENTERED, 1, 2).setValues([[b.entered + n, new Date()]]);
    log_(b.id, b.name, '입장', '성공', `${n}명 입장 (${b.entered + n}/${b.qty})`);
    return { booking: findBooking_(b.id).b, summary: entrySummary_() };
  });
}

/** 입장 되돌리기 (잘못 누른 경우) */
function apiUndoCheckin(id) {
  return api_(() => {
    const { sh, row, b } = findBooking_(id);
    if (b.entered < 1) throw new Error('입장 기록이 없습니다.');
    sh.getRange(row, C.ENTERED, 1, 2).setValues([[b.entered - 1, b.entered - 1 ? new Date() : '']]);
    log_(b.id, b.name, '입장취소', '성공', `1명 취소 (${b.entered - 1}/${b.qty})`);
    return { booking: findBooking_(id).b, summary: entrySummary_() };
  });
}

function assertAdmin_() {
  const admins = String(getSettings_()['관리자이메일'] || '')
    .split(',').map(x => x.trim().toLowerCase()).filter(Boolean);
  if (!admins.length) return;
  const me = (Session.getActiveUser().getEmail() || '').toLowerCase();
  if (admins.indexOf(me) < 0) throw new Error('관리자 권한이 없습니다. (' + (me || '이메일 확인 불가') + ')');
}

function api_(fn) {
  assertAdmin_();
  return withLock_(fn);
}

function apiGetData() {
  return api_(() => {
    syncResponses_(); // 트리거가 놓친 응답도 대시보드 열 때 보충
    const s = getSettings_();
    const list = readBookings_();
    return { settings: s, bookings: list, stats: computeStats_(list), logs: readLogs_(50),
      quota: MailApp.getRemainingDailyQuota(), now: fmtDate_(new Date()) };
  });
}

/** 입금 상태 변경. 입금완료 + 자동발송 Y면 확정 메일까지 처리 */
function apiSetPayment(id, status) {
  return api_(() => {
    if ([PAY.UNPAID, PAY.PAID, PAY.CANCELED].indexOf(status) < 0) throw new Error('잘못된 상태값');
    const { sh, row, b } = findBooking_(id);
    const prevPaidAt = sh.getRange(row, C.PAID_AT).getValue();
    sh.getRange(row, C.PAY, 1, 2).setValues([[status, status === PAY.PAID ? (prevPaidAt || new Date()) : '']]);
    let mail = null;
    if (status === PAY.PAID && DONE_MAIL.indexOf(b.mail) < 0) {
      if (!validEmail_(b.email)) mail = { noEmail: true }; // 문자 수동 안내 대상
      else if (yes_(getSettings_()['입금확인시자동발송'])) {
        try { mail = sendMail_(id, 'CONFIRM', {}); } catch (err) { mail = { error: err.message }; }
      }
    }
    return { booking: findBooking_(id).b, mail };
  });
}

function apiSendConfirm(id, force) {
  return api_(() => {
    const result = sendMail_(id, 'CONFIRM', { force: !!force });
    return { booking: findBooking_(id).b, mail: result };
  });
}

/** 입금완료인데 아직 확정 메일을 못 받은 사람 전체 발송 */
function apiSendPending() {
  return api_(() => {
    const waiting = readBookings_().filter(b => b.pay === PAY.PAID && DONE_MAIL.indexOf(b.mail) < 0);
    const targets = waiting.filter(b => validEmail_(b.email));
    let ok = 0; const fails = [];
    targets.forEach(b => {
      try { if (sendMail_(b.id, 'CONFIRM', {}).sent) ok++; } catch (err) { fails.push(`${b.name}: ${err.message}`); }
    });
    return { ok, fails, noEmail: waiting.length - targets.length };
  });
}

/** 이메일이 없는 예매자: 관리자가 문자/카톡으로 직접 안내한 뒤 완료 표시 */
function apiMarkManual(id, done) {
  return api_(() => {
    const { sh, row, b } = findBooking_(id);
    if (b.pay !== PAY.PAID) throw new Error('입금완료 상태에서만 안내 완료 처리할 수 있습니다.');
    sh.getRange(row, C.MAIL, 1, 2).setValues([done ? [MAIL.MANUAL, new Date()] : [MAIL.NONE, '']]);
    log_(id, b.phone, done ? '문자(수동)' : '문자(취소)', '성공', done ? '관리자가 직접 안내' : '안내 완료 표시 해제');
    return { booking: findBooking_(id).b };
  });
}

function apiSaveMemo(id, memo) {
  return api_(() => {
    const { sh, row } = findBooking_(id);
    sh.getRange(row, C.MEMO).setValue(String(memo).slice(0, 500));
    return true;
  });
}

function apiSaveSettings(obj) {
  return api_(() => {
    const allowed = DEFAULT_SETTINGS.map(r => r[0]);
    const clean = {};
    Object.keys(obj).filter(k => allowed.indexOf(k) >= 0).forEach(k => clean[k] = obj[k]);
    saveSettings_(clean);
    return getSettings_();
  });
}

/** 가격 변경 후 미입금 건 금액 재계산 (입금완료 건은 건드리지 않음) */
function apiRecalcUnpaid() {
  return api_(() => {
    const price = toNum_(getSettings_()['사전예매가격']);
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.BOOKINGS);
    let n = 0;
    readBookings_().forEach(b => {
      if (b.pay === PAY.UNPAID && b.amount !== b.qty * price) { sh.getRange(b.row, C.AMOUNT).setValue(b.qty * price); n++; }
    });
    return n;
  });
}

/* ───────────────────────── 유틸 ───────────────────────── */

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('다른 작업이 진행 중입니다. 잠시 후 다시 시도하세요.');
  try { return fn(); } finally { lock.releaseLock(); }
}
function fmtDate_(d, pattern) {
  if (!d) return '';
  if (!(d instanceof Date)) return String(d);
  return Utilities.formatDate(d, TZ, pattern || 'yyyy-MM-dd HH:mm');
}
/** 시트가 01012345678을 숫자 1012345678로 바꾸는 문제 보정 + 하이픈 통일 */
function normPhone_(v) {
  let d = String(v || '').replace(/[^0-9]/g, '');
  if (/^1[0-9]{8,9}$/.test(d)) d = '0' + d;
  if (/^01[0-9]{9}$/.test(d)) return d.replace(/(\d{3})(\d{4})(\d{4})/, '$1-$2-$3');
  if (/^01[0-9]{8}$/.test(d)) return d.replace(/(\d{3})(\d{3})(\d{4})/, '$1-$2-$3');
  return String(v || '').trim();
}
function validEmail_(e) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(e || '').trim()); }
function toNum_(v) { return Number(String(v == null ? '' : v).replace(/[^0-9.-]/g, '')) || 0; }
function yes_(v) { return /^(y|yes|true|1|예|on)$/i.test(String(v).trim()); }

// Node 환경 테스트용 (Apps Script에서는 무시됨)
if (typeof module !== 'undefined') module.exports = { mapColumns_, render_, computeStats_, toNum_, yes_, normPhone_ };
