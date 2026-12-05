/**
 * 모바일 청첩장 참석 여부(RSVP) Google Apps Script 백엔드
 *
 * 사용법: rsvp/SETUP.md 참고
 * 1. 구글 스프레드시트 > 확장 프로그램 > Apps Script 에 이 코드를 붙여넣기
 * 2. 배포 > 새 배포 > 웹 앱 (실행 사용자: 나, 액세스 권한: 모든 사용자)
 * 3. 발급된 웹 앱 URL을 index.html의 RSVP_SCRIPT_URL 에 입력
 */

var RSVP_SHEET_NAME = 'RSVP';
var SUMMARY_SHEET_NAME = '요약';
var HEADERS = [
  '제출일시',
  '수정일시',
  '구분',
  '참석여부',
  '성함',
  '연락처뒤4자리',
  '참석인원',
  '식사여부',
  '메시지'
];

function doGet() {
  return jsonResponse({
    status: 'ok',
    message: 'Wedding RSVP endpoint is running.'
  });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ status: 'error', message: '요청 데이터가 비어 있습니다.' });
    }

    var data = JSON.parse(e.postData.contents);

    var side = sanitizeCell(data.side);
    var attendance = sanitizeCell(data.attendance);
    var name = sanitizeCell(data.name);
    var phoneLast4 = sanitizePhoneLast4(data.phoneLast4);
    var isAttending = attendance === '참석';
    var guests = isAttending ? clampInt(data.guests, 1, 10, 1) : 0;
    var meal = isAttending ? sanitizeCell(data.meal || '미정') : '해당없음';
    var message = sanitizeCell(data.message).slice(0, 200);

    if (!name) {
      return jsonResponse({ status: 'error', message: '성함을 입력해 주세요.' });
    }
    if (side !== '신랑측' && side !== '신부측') {
      return jsonResponse({ status: 'error', message: '신랑측/신부측을 선택해 주세요.' });
    }
    if (attendance !== '참석' && attendance !== '불참') {
      return jsonResponse({ status: 'error', message: '참석 여부를 선택해 주세요.' });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = getOrCreateRsvpSheet(ss);
    ensureSummarySheet(ss);

    var nowStr = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');

    // 기존 동일 응답(구분 + 성함 + 연락처뒤4자리)이 있으면 덮어쓰기(수정)
    var existingRowIndex = findExistingRow(sheet, side, name, phoneLast4);
    if (existingRowIndex > 0) {
      var originalSubmittedAt = sheet.getRange(existingRowIndex, 1).getValue() || nowStr;
      sheet.getRange(existingRowIndex, 1, 1, HEADERS.length).setValues([[
        originalSubmittedAt,
        nowStr,
        side,
        attendance,
        name,
        phoneLast4 ? ("'" + phoneLast4) : '',
        guests,
        meal,
        message
      ]]);
      return jsonResponse({
        status: 'success',
        updated: true,
        message: '참석 의사가 수정되었습니다.'
      });
    }

    sheet.appendRow([
      nowStr,
      '',
      side,
      attendance,
      name,
      phoneLast4 ? ("'" + phoneLast4) : '',
      guests,
      meal,
      message
    ]);

    return jsonResponse({
      status: 'success',
      updated: false,
      message: '참석 의사가 전달되었습니다.'
    });
  } catch (err) {
    return jsonResponse({
      status: 'error',
      message: '저장 중 오류가 발생했습니다: ' + err.toString()
    });
  } finally {
    lock.releaseLock();
  }
}

function getOrCreateRsvpSheet(ss) {
  var sheet = ss.getSheetByName(RSVP_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(RSVP_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setFontWeight('bold')
      .setBackground('#eaf3f2');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function ensureSummarySheet(ss) {
  var summary = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (summary) return summary;

  summary = ss.insertSheet(SUMMARY_SHEET_NAME);
  var rows = [
    ['항목', '전체', '신랑측', '신부측'],
    [
      '총 응답 건수',
      '=COUNTA(RSVP!E2:E)',
      '=COUNTIF(RSVP!C2:C,"신랑측")',
      '=COUNTIF(RSVP!C2:C,"신부측")'
    ],
    [
      '참석 응답 건수',
      '=COUNTIF(RSVP!D2:D,"참석")',
      '=COUNTIFS(RSVP!C2:C,"신랑측",RSVP!D2:D,"참석")',
      '=COUNTIFS(RSVP!C2:C,"신부측",RSVP!D2:D,"참석")'
    ],
    [
      '불참 응답 건수',
      '=COUNTIF(RSVP!D2:D,"불참")',
      '=COUNTIFS(RSVP!C2:C,"신랑측",RSVP!D2:D,"불참")',
      '=COUNTIFS(RSVP!C2:C,"신부측",RSVP!D2:D,"불참")'
    ],
    [
      '총 참석 인원 (본인 포함)',
      '=SUMIF(RSVP!D2:D,"참석",RSVP!G2:G)',
      '=SUMIFS(RSVP!G2:G,RSVP!C2:C,"신랑측",RSVP!D2:D,"참석")',
      '=SUMIFS(RSVP!G2:G,RSVP!C2:C,"신부측",RSVP!D2:D,"참석")'
    ],
    [
      '식사 예정 인원',
      '=SUMIFS(RSVP!G2:G,RSVP!D2:D,"참석",RSVP!H2:H,"식사 예정")',
      '=SUMIFS(RSVP!G2:G,RSVP!C2:C,"신랑측",RSVP!D2:D,"참석",RSVP!H2:H,"식사 예정")',
      '=SUMIFS(RSVP!G2:G,RSVP!C2:C,"신부측",RSVP!D2:D,"참석",RSVP!H2:H,"식사 예정")'
    ],
    [
      '식사 안 함 인원',
      '=SUMIFS(RSVP!G2:G,RSVP!D2:D,"참석",RSVP!H2:H,"식사 안 함")',
      '=SUMIFS(RSVP!G2:G,RSVP!C2:C,"신랑측",RSVP!D2:D,"참석",RSVP!H2:H,"식사 안 함")',
      '=SUMIFS(RSVP!G2:G,RSVP!C2:C,"신부측",RSVP!D2:D,"참석",RSVP!H2:H,"식사 안 함")'
    ],
    [
      '식사 미정 인원',
      '=SUMIFS(RSVP!G2:G,RSVP!D2:D,"참석",RSVP!H2:H,"미정")',
      '=SUMIFS(RSVP!G2:G,RSVP!C2:C,"신랑측",RSVP!D2:D,"참석",RSVP!H2:H,"미정")',
      '=SUMIFS(RSVP!G2:G,RSVP!C2:C,"신부측",RSVP!D2:D,"참석",RSVP!H2:H,"미정")'
    ]
  ];

  summary.getRange(1, 1, rows.length, 4).setValues(rows);
  summary.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#eaf3f2');
  summary.autoResizeColumns(1, 4);
  return summary;
}

function findExistingRow(sheet, side, name, phoneLast4) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;

  // C: 구분(3), E: 성함(5), F: 연락처뒤4자리(6)
  var values = sheet.getRange(2, 3, lastRow - 1, 4).getDisplayValues();
  for (var i = values.length - 1; i >= 0; i--) {
    var rowSide = String(values[i][0] || '').trim();
    var rowName = String(values[i][2] || '').trim();
    var rowPhone = String(values[i][3] || '').replace(/\D/g, '').slice(-4);
    if (rowSide === side && rowName === name && rowPhone === phoneLast4) {
      return i + 2;
    }
  }
  return -1;
}

function sanitizeCell(val) {
  var s = String(val == null ? '' : val).trim();
  // 스프레드시트 수식 인젝션 방지
  if (/^[=+\-@]/.test(s)) {
    return "'" + s;
  }
  return s;
}

function sanitizePhoneLast4(val) {
  return String(val == null ? '' : val).replace(/\D/g, '').slice(-4);
}

function clampInt(val, min, max, fallback) {
  var n = parseInt(val, 10);
  if (isNaN(n)) return fallback;
  return Math.max(min, Math.min(max, n));
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
