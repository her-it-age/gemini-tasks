/**
 * Gemini Tasks — Google Apps Script JSON API 백엔드 (Code.gs)
 *
 * 대상 시트: 대화 주제 & 진행 현황 대시보드
 * Spreadsheet ID: 1_cwuei6K2-imT-0EwfJDLMC1oSgZqbEAybJO11ji_MA
 *
 * 보안 설정:
 * 1. Apps Script 왼쪽 메뉴 [프로젝트 설정] → [스크립트 속성]에
 *    속성명: API_TOKEN / 값: 본인만 아는 긴 비밀번호(예: 랜덤 24자 이상) 추가 권장.
 * 2. 스크립트 속성을 사용하지 않을 경우 아래 DEFAULT_API_TOKEN 값을 변경해도 됩니다.
 * 3. 배포 시 [웹 앱] → 실행 사용자: 나 / 액세스 권한: 모든 사용자(Anyone)로 설정.
 * 4. 코드 수정 후 재배포할 때는 [배포 관리 → 연필 아이콘 → 새 버전]으로 배포해야 기존 URL이 유지됩니다.
 */

const SPREADSHEET_ID = '1_cwuei6K2-imT-0EwfJDLMC1oSgZqbEAybJO11ji_MA';
const TRACKER_SHEET_NAME = '주제별_트래커';
const COMMENT_SHEET_NAME = '코멘트_기록';
const ROUTINE_SHEET_NAME = '루틴_목록';
const SYNC_SHEET_NAME = '동기화_상태';
const TIMEZONE = 'Asia/Seoul';

// 스크립트 속성(API_TOKEN)이 설정되어 있지 않을 때만 사용되는 폴백 상수
const DEFAULT_API_TOKEN = 'CHANGE_THIS_TO_YOUR_SECRET_TOKEN';

const ALLOWED_STATUSES = ['미해결 / 진행중', '대기중', '상시 운영', '완료'];
const ALLOWED_CATEGORIES = ['여행', '웨딩/사진', '쇼핑/중고', '개발/업무', '민원/행정', '캘린더/자동화'];
const ALLOWED_COMMENT_TAGS = ['일반 메모', '완료 요청', '상태 변경', '수정 요청'];
const ALLOWED_ROUTINE_STATUSES = ['활성', '일시중지'];

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getExpectedToken_() {
  const fromProps = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  return String(fromProps || DEFAULT_API_TOKEN || '').trim();
}

function verifyToken_(token) {
  const expected = getExpectedToken_();
  if (!expected || expected === 'CHANGE_THIS_TO_YOUR_SECRET_TOKEN') {
    throw new Error('서버에 API_TOKEN이 설정되지 않았습니다. 스크립트 속성 또는 Code.gs 상수를 설정해 주세요.');
  }
  if (String(token || '').trim() !== expected) {
    throw new Error('API 토큰이 올바르지 않습니다.');
  }
}

/**
 * GET 요청: 상태 확인 또는 토큰 검증된 데이터 조회
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    if (params.action === 'getDashboardData') {
      verifyToken_(params.token);
      return jsonResponse_({ ok: true, data: getDashboardData() });
    }
    return jsonResponse_({
      ok: true,
      service: 'Gemini Tasks JSON API',
      timestamp: nowTimestampStr_()
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: (err && err.message) ? err.message : String(err)
    });
  }
}

/**
 * POST 요청: CORS preflight 회피를 위해 프론트엔드에서
 * Content-Type: text/plain;charset=utf-8 으로 JSON 문자열 전송
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    verifyToken_(body.token);

    const action = String(body.action || '').trim();
    const p = body.payload || {};
    let data = null;

    switch (action) {
      case 'getDashboardData':
        data = getDashboardData();
        break;
      case 'requestSync':
        data = requestSync();
        break;
      case 'toggleDone':
        data = toggleDone(p.rowIndex, p.isDone);
        break;
      case 'saveTopic':
        data = saveTopic(p.topic || p);
        break;
      case 'deleteTopic':
        data = deleteTopic(p.rowIndex);
        break;
      case 'addComment':
        data = addComment(p.topicRowIndex, p.tag || '일반 메모', p.text);
        break;
      case 'toggleCommentStatus':
        data = toggleCommentStatus(p.commentId);
        break;
      case 'deleteComment':
        data = deleteComment(p.commentId);
        break;
      case 'saveRoutine':
        data = saveRoutine(p.routine || p);
        break;
      default:
        throw new Error('지원하지 않는 요청(action)입니다: ' + action);
    }

    return jsonResponse_({ ok: true, data: data });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: (err && err.message) ? err.message : String(err)
    });
  }
}

function getSpreadsheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active && active.getSheetByName(TRACKER_SHEET_NAME)) {
    return active;
  }
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getTrackerSheet_() {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(TRACKER_SHEET_NAME);
  if (!sheet) {
    throw new Error('시트를 찾을 수 없습니다: ' + TRACKER_SHEET_NAME);
  }
  return sheet;
}

function ensureCommentSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(COMMENT_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(COMMENT_SHEET_NAME);
    const headers = ['코멘트ID', '주제행번호', '주제', '유형', '내용', '작성일시', '처리상태'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#F1F5F9');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 150);
    sheet.setColumnWidth(2, 95);
    sheet.setColumnWidth(3, 240);
    sheet.setColumnWidth(4, 100);
    sheet.setColumnWidth(5, 360);
    sheet.setColumnWidth(6, 145);
    sheet.setColumnWidth(7, 90);
    SpreadsheetApp.flush();
  }
  return sheet;
}

function ensureRoutineSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(ROUTINE_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(ROUTINE_SHEET_NAME);
    const headers = ['루틴ID', '루틴명', '실행주기', '상태', '설명/조건', '수정요청메모', '최종수정일시'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#F1F5F9');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 80);
    sheet.setColumnWidth(2, 240);
    sheet.setColumnWidth(3, 150);
    sheet.setColumnWidth(4, 90);
    sheet.setColumnWidth(5, 380);
    sheet.setColumnWidth(6, 260);
    sheet.setColumnWidth(7, 145);
    SpreadsheetApp.flush();
  }
  return sheet;
}

function ensureSyncSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SYNC_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SYNC_SHEET_NAME);
    const headers = ['항목', '상태', '요청일시'];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#F1F5F9');
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(2, 110);
    sheet.setColumnWidth(3, 160);
    SpreadsheetApp.flush();
  }
  return sheet;
}

function todayStr_() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
}

function nowTimestampStr_() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm');
}

function formatCellDate_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE, 'yyyy-MM-dd');
  }
  return String(val).trim();
}

function formatCellDateTime_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TIMEZONE, 'yyyy-MM-dd HH:mm');
  }
  return String(val).trim();
}

function sanitizeUrl_(url) {
  const s = String(url || '').trim();
  return /^https?:\/\//i.test(s) ? s : '';
}

function getDashboardData() {
  const ss = getSpreadsheet_();
  const tracker = getTrackerSheet_();
  const commentSheet = ensureCommentSheet_();
  const routineSheet = ensureRoutineSheet_();
  const syncSheet = ensureSyncSheet_();

  const commentsByTitle = {};
  const commentsByRow = {};
  const cLastRow = commentSheet.getLastRow();
  if (cLastRow >= 2) {
    const cValues = commentSheet.getRange(2, 1, cLastRow - 1, 7).getValues();
    for (let i = 0; i < cValues.length; i++) {
      const r = cValues[i];
      const text = String(r[4] || '').trim();
      if (!text) continue;
      const comment = {
        id: String(r[0] || ('c-' + (i + 2))),
        rowIndex: Number(r[1]) || 0,
        topicTitle: String(r[2] || '').trim(),
        tag: ALLOWED_COMMENT_TAGS.indexOf(String(r[3] || '').trim()) >= 0 ? String(r[3]).trim() : '일반 메모',
        text: text,
        createdAt: formatCellDateTime_(r[5]),
        status: String(r[6] || '대기').trim(),
        sheetRow: i + 2
      };
      if (comment.topicTitle) {
        if (!commentsByTitle[comment.topicTitle]) commentsByTitle[comment.topicTitle] = [];
        commentsByTitle[comment.topicTitle].push(comment);
      } else if (comment.rowIndex) {
        if (!commentsByRow[comment.rowIndex]) commentsByRow[comment.rowIndex] = [];
        commentsByRow[comment.rowIndex].push(comment);
      }
    }
  }

  const topics = [];
  const lastRow = tracker.getLastRow();
  if (lastRow >= 2) {
    const values = tracker.getRange(2, 1, lastRow - 1, 8).getValues();
    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const title = String(row[2] || '').trim();
      if (!title) continue;
      const sheetRow = i + 2;
      const checked = row[0] === true || String(row[0]).toUpperCase() === 'TRUE';
      const statusRaw = String(row[3] || '').trim();
      const status = ALLOWED_STATUSES.indexOf(statusRaw) >= 0 ? statusRaw : (checked ? '완료' : '미해결 / 진행중');
      const matchedComments = (commentsByTitle[title] || []).concat(commentsByRow[sheetRow] || []);

      topics.push({
        rowIndex: sheetRow,
        checked: checked,
        category: String(row[1] || '개발/업무').trim(),
        title: title,
        status: status,
        done: String(row[4] || '').trim(),
        next: String(row[5] || '').trim(),
        link: sanitizeUrl_(row[6]),
        updatedAt: formatCellDate_(row[7]) || todayStr_(),
        comments: matchedComments
      });
    }
  }

  const routines = [];
  const rLastRow = routineSheet.getLastRow();
  if (rLastRow >= 2) {
    const rValues = routineSheet.getRange(2, 1, rLastRow - 1, 7).getValues();
    for (let i = 0; i < rValues.length; i++) {
      const rv = rValues[i];
      const rName = String(rv[1] || '').trim();
      if (!rName) continue;
      const rStatusRaw = String(rv[3] || '').trim();
      routines.push({
        rowIndex: i + 2,
        id: String(rv[0] || ('r-' + (i + 1))).trim(),
        name: rName,
        schedule: String(rv[2] || '').trim(),
        status: ALLOWED_ROUTINE_STATUSES.indexOf(rStatusRaw) >= 0 ? rStatusRaw : '활성',
        description: String(rv[4] || '').trim(),
        note: String(rv[5] || '').trim(),
        updatedAt: formatCellDateTime_(rv[6])
      });
    }
  }

  let syncStatus = { state: '동기화됨', lastRequestedAt: '' };
  if (syncSheet.getLastRow() >= 2) {
    const sRow = syncSheet.getRange(2, 1, 1, 3).getValues()[0];
    syncStatus = {
      state: String(sRow[1] || '동기화됨').trim(),
      lastRequestedAt: formatCellDateTime_(sRow[2])
    };
  }

  const nowTs = nowTimestampStr_();
  return {
    spreadsheetUrl: ss.getUrl(),
    today: todayStr_(),
    syncedAt: nowTs,
    updatedAt: nowTs,
    syncStatus: syncStatus,
    topics: topics,
    routines: routines
  };
}

function requestSync() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const syncSheet = ensureSyncSheet_();
    const ts = nowTimestampStr_();
    syncSheet.getRange(2, 1, 1, 3).setValues([['manual_sync', '동기화 요청', ts]]);
    SpreadsheetApp.flush();
    return {
      ok: true,
      state: '동기화 중',
      requestedAt: ts
    };
  } finally {
    lock.releaseLock();
  }
}

function saveRoutine(routine) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!routine || !String(routine.name || '').trim()) {
      throw new Error('루틴명을 입력해 주세요.');
    }
    const sheet = ensureRoutineSheet_();
    const status = ALLOWED_ROUTINE_STATUSES.indexOf(routine.status) >= 0 ? routine.status : '활성';
    const name = String(routine.name).trim();
    const schedule = String(routine.schedule || '').trim();
    const description = String(routine.description || '').trim();
    const note = String(routine.note || '').trim();
    const updatedAt = nowTimestampStr_();

    let targetRow = Number(routine.rowIndex) || 0;
    const lastRow = sheet.getLastRow();
    if ((!targetRow || targetRow < 2 || targetRow > lastRow) && routine.id && lastRow >= 2) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0]).trim() === String(routine.id).trim()) {
          targetRow = i + 2;
          break;
        }
      }
    }

    if (targetRow >= 2 && targetRow <= lastRow) {
      const existingId = String(sheet.getRange(targetRow, 1).getValue() || routine.id || ('r-' + targetRow)).trim();
      sheet.getRange(targetRow, 1, 1, 7).setValues([[existingId, name, schedule, status, description, note, updatedAt]]);
    } else {
      const newRow = lastRow + 1;
      const newId = String(routine.id || ('r-' + new Date().getTime())).trim();
      sheet.getRange(newRow, 1, 1, 7).setValues([[newId, name, schedule, status, description, note, updatedAt]]);
      const rule = SpreadsheetApp.newDataValidation()
        .requireValueInList(ALLOWED_ROUTINE_STATUSES, true)
        .setAllowInvalid(false)
        .build();
      sheet.getRange(newRow, 4).setDataValidation(rule);
    }

    SpreadsheetApp.flush();
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

function toggleDone(rowIndex, isDone) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const rIdx = Number(rowIndex);
    const sheet = getTrackerSheet_();
    if (!rIdx || rIdx < 2 || rIdx > sheet.getLastRow()) {
      throw new Error('유효하지 않은 행 번호입니다: ' + rowIndex);
    }
    const doneBool = Boolean(isDone);
    const newStatus = doneBool ? '완료' : '미해결 / 진행중';
    const today = todayStr_();

    sheet.getRange(rIdx, 1).setValue(doneBool);
    sheet.getRange(rIdx, 4).setValue(newStatus);
    sheet.getRange(rIdx, 8).setValue(today);
    SpreadsheetApp.flush();

    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

function saveTopic(topic) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!topic || !String(topic.title || '').trim()) {
      throw new Error('주제를 입력해 주세요.');
    }

    const sheet = getTrackerSheet_();
    const category = ALLOWED_CATEGORIES.indexOf(topic.category) >= 0 ? topic.category : '개발/업무';
    const title = String(topic.title).trim();
    const status = ALLOWED_STATUSES.indexOf(topic.status) >= 0 ? topic.status : '미해결 / 진행중';
    const checked = status === '완료';
    const done = String(topic.done || '').trim();
    const next = String(topic.next || '').trim();
    const link = sanitizeUrl_(topic.link);
    const updatedAt = /^\d{4}-\d{2}-\d{2}$/.test(String(topic.updatedAt || '')) ? String(topic.updatedAt) : todayStr_();

    const rowValues = [checked, category, title, status, done, next, link, updatedAt];
    const rIdx = Number(topic.rowIndex);

    if (rIdx && rIdx >= 2 && rIdx <= sheet.getLastRow()) {
      const oldTitle = String(sheet.getRange(rIdx, 3).getValue() || '').trim();
      sheet.getRange(rIdx, 1, 1, 8).setValues([rowValues]);
      sheet.getRange(rIdx, 1).insertCheckboxes();

      if (oldTitle && oldTitle !== title) {
        const commentSheet = ensureCommentSheet_();
        const cLast = commentSheet.getLastRow();
        if (cLast >= 2) {
          const titles = commentSheet.getRange(2, 3, cLast - 1, 1).getValues();
          for (let i = 0; i < titles.length; i++) {
            if (String(titles[i][0] || '').trim() === oldTitle) {
              commentSheet.getRange(i + 2, 3).setValue(title);
            }
          }
        }
      }
    } else {
      const newRow = sheet.getLastRow() + 1;
      sheet.getRange(newRow, 1, 1, 8).setValues([rowValues]);
      sheet.getRange(newRow, 1).insertCheckboxes();
      const statusRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(ALLOWED_STATUSES, true)
        .setAllowInvalid(false)
        .build();
      sheet.getRange(newRow, 4).setDataValidation(statusRule);
    }

    SpreadsheetApp.flush();
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

function deleteTopic(rowIndex) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const rIdx = Number(rowIndex);
    const sheet = getTrackerSheet_();
    if (!rIdx || rIdx < 2 || rIdx > sheet.getLastRow()) {
      throw new Error('유효하지 않은 행 번호입니다: ' + rowIndex);
    }
    sheet.deleteRow(rIdx);
    SpreadsheetApp.flush();
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

function addComment(topicRowIndex, tag, text) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const content = String(text || '').trim();
    if (!content) {
      throw new Error('코멘트 내용을 입력해 주세요.');
    }
    const rIdx = Number(topicRowIndex);
    const tracker = getTrackerSheet_();
    if (!rIdx || rIdx < 2 || rIdx > tracker.getLastRow()) {
      throw new Error('코멘트를 연결할 주제 행을 찾을 수 없습니다.');
    }
    const topicTitle = String(tracker.getRange(rIdx, 3).getValue() || '').trim();
    const safeTag = ALLOWED_COMMENT_TAGS.indexOf(String(tag || '').trim()) >= 0 ? String(tag).trim() : '일반 메모';
    const commentId = 'c-' + new Date().getTime() + '-' + Math.floor(Math.random() * 1000);
    const createdAt = nowTimestampStr_();

    const commentSheet = ensureCommentSheet_();
    commentSheet.appendRow([commentId, rIdx, topicTitle, safeTag, content, createdAt, '대기']);
    SpreadsheetApp.flush();

    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

function toggleCommentStatus(commentId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const commentSheet = ensureCommentSheet_();
    const cLast = commentSheet.getLastRow();
    if (cLast < 2) return getDashboardData();
    const ids = commentSheet.getRange(2, 1, cLast - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(commentId)) {
        const cur = String(commentSheet.getRange(i + 2, 7).getValue() || '대기').trim();
        commentSheet.getRange(i + 2, 7).setValue(cur === '반영됨' ? '대기' : '반영됨');
        break;
      }
    }
    SpreadsheetApp.flush();
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

function deleteComment(commentId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const commentSheet = ensureCommentSheet_();
    const cLast = commentSheet.getLastRow();
    if (cLast < 2) return getDashboardData();
    const ids = commentSheet.getRange(2, 1, cLast - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(commentId)) {
        commentSheet.deleteRow(i + 2);
        break;
      }
    }
    SpreadsheetApp.flush();
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}
