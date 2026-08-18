/**
 * 자율학습 출입 시스템 - 백엔드
 * 데이터는 이 스크립트가 자동으로 만드는 전용 구글시트("자율학습 출입 시스템 - 데이터")에 쌓입니다.
 * 시트 3개: Students(학생 계정), State(현재 상태 1인 1행), Log(입/출 이력, 랭킹 집계용)
 */

const SS_ID_PROP = 'SPREADSHEET_ID';
const SHEET_STUDENTS = 'Students';
const SHEET_STATE = 'State';
const SHEET_LOG = 'Log';
const SHEET_SUPERVISOR_LOG = 'SupervisorLog';
const ADMIN_HASH_PROP = 'ADMIN_PWD_HASH';
const ADMIN_SALT_PROP = 'ADMIN_PWD_SALT';
const SUPERVISOR_PROP = 'SUPERVISOR_NAME';
const SUPERVISOR_START_PROP = 'SUPERVISOR_START_ISO';
const MAX_FAIL = 5;
const LOCK_SECONDS = 300; // 5분
const ADMIN_TOKEN_SECONDS = 1800; // 30분

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('자율학습 출입 시스템')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no');
}

/** 최초 실행 시 전용 스프레드시트를 자동 생성하고, 그 이후는 계속 같은 시트를 씀 */
function getSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(SS_ID_PROP);
  let ss = null;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (err) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('자율학습 출입 시스템 - 데이터');
    props.setProperty(SS_ID_PROP, ss.getId());
  }
  ensureSheet_(ss, SHEET_STUDENTS, ['StudentId', 'Name', 'Salt', 'PasswordHash', 'RegisteredAt']);
  ensureSheet_(ss, SHEET_STATE, ['StudentId', 'Name', 'Status', 'InTime', 'LastActionTime']);
  ensureSheet_(ss, SHEET_LOG, ['Timestamp', 'StudentId', 'Name', 'Action', 'Status', 'DurationMinutes']);
  ensureSheet_(ss, SHEET_SUPERVISOR_LOG, ['SupervisorName', 'StartTime', 'EndTime', 'DurationMinutes']);
  const stub = ss.getSheetByName('Sheet1');
  if (stub && ss.getSheets().length > 1) ss.deleteSheet(stub);
  return ss;
}

function ensureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function hash_(text, salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + text);
  return bytes.map(function (b) { return (b < 0 ? b + 256 : b).toString(16).padStart(2, '0'); }).join('');
}

function sanitizeName_(name) {
  // 한글/영문/공백만 허용 (특수문자·스크립트 문자열 저장 방지)
  return String(name).replace(/[^가-힣a-zA-Z\s]/g, '').trim().slice(0, 20);
}

/** ---------- 관리자 비밀번호 ---------- */

function ensureAdminPassword_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(ADMIN_HASH_PROP)) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (props.getProperty(ADMIN_HASH_PROP)) return; // 그 사이 다른 요청이 이미 초기화했을 수 있음
    const salt = Utilities.getUuid();
    props.setProperty(ADMIN_SALT_PROP, salt);
    props.setProperty(ADMIN_HASH_PROP, hash_('9999', salt)); // 최초 기본값. 아래 setAdminPassword_로 꼭 변경할 것.
  } finally {
    lock.releaseLock();
  }
}

/** 관리자 비밀번호가 안 맞을 때: Apps Script 편집기 상단 함수 선택 드롭다운에서
 *  resetAdminPasswordTo9999 를 골라 ▶ 실행하면 비번이 9999로 강제 초기화됩니다.
 *  (이름 끝에 _ 를 붙이면 편집기 드롭다운에서 안 보이므로 일부러 붙이지 않음) */
function resetAdminPasswordTo9999() {
  setAdminPassword_('9999');
}

/** 관리자 비밀번호를 1234로 바꾸고 싶을 때: 편집기 함수 드롭다운에서
 *  resetAdminPasswordTo1234 를 골라 ▶ 실행하세요. */
function resetAdminPasswordTo1234() {
  setAdminPassword_('1234');
}

/** 관리자 비밀번호 확인. 통과하면 30분짜리 관리자 토큰 발급 (랭킹 등 민감 데이터 접근용) */
function verifyAdminPassword(pwd) {
  ensureAdminPassword_();
  const props = PropertiesService.getScriptProperties();
  const salt = props.getProperty(ADMIN_SALT_PROP);
  const ok = hash_(String(pwd), salt) === props.getProperty(ADMIN_HASH_PROP);
  if (!ok) return { valid: false };
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('admin_' + token, '1', ADMIN_TOKEN_SECONDS);
  return { valid: true, token: token };
}

function isAdminToken_(token) {
  return !!token && CacheService.getScriptCache().get('admin_' + token) === '1';
}

/**
 * 관리자 비밀번호를 임의의 값으로 바꾸는 내부 함수. 이름 끝에 _ 가 있어 편집기 드롭다운에
 * 직접 뜨지 않고, 인자도 필요해서 드롭다운만으로는 실행할 수 없습니다.
 * 9999/1234가 아닌 다른 비번을 쓰고 싶으면 이 파일 아래쪽에 임시로
 *   function 임시실행() { setAdminPassword_('원하는비번'); }
 * 를 추가하고 그 "임시실행" 함수를 드롭다운에서 골라 실행한 뒤 지우세요.
 * 9999 → 임의 4자리로 바꾸는 것뿐이라면 위의 resetAdminPasswordTo1234 처럼
 * 고정값 버튼 함수를 하나 더 추가하는 편이 더 쉽습니다.
 */
function setAdminPassword_(newPwd) {
  const props = PropertiesService.getScriptProperties();
  const salt = Utilities.getUuid();
  props.setProperty(ADMIN_SALT_PROP, salt);
  props.setProperty(ADMIN_HASH_PROP, hash_(String(newPwd), salt));
}

/**
 * 감독 교사 이름 표시용 내부 함수 (이름 끝 _ 때문에 편집기 드롭다운엔 안 뜸, 인자도 필요).
 * 바꾸려면 이 파일 아래쪽에 임시로
 *   function 이름설정() { setSupervisorName_('김선생'); }
 * 를 추가해 그 함수를 드롭다운에서 실행한 뒤 지우세요.
 */
function setSupervisorName_(name) {
  PropertiesService.getScriptProperties().setProperty(SUPERVISOR_PROP, String(name));
}

/** ---------- 로그인 실패 잠금 (무차별 대입 방지) ---------- */

function checkLock_(id) {
  return Number(CacheService.getScriptCache().get('fail_' + id) || 0) >= MAX_FAIL;
}
function registerFail_(id) {
  const cache = CacheService.getScriptCache();
  const key = 'fail_' + id;
  cache.put(key, String(Number(cache.get(key) || 0) + 1), LOCK_SECONDS);
}
function clearFail_(id) {
  CacheService.getScriptCache().remove('fail_' + id);
}

/** ---------- 학생 조회/등록 ---------- */

function findRow_(sheet, id) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) return { row: i + 1, data: data[i] };
  }
  return null;
}

function registerStudent(id, name, pwd) {
  id = String(id).trim();
  name = sanitizeName_(name);
  pwd = String(pwd).trim();
  if (!/^[0-9]{1,10}$/.test(id)) return { message: '학번은 숫자만 입력해주세요.' };
  if (!name) return { message: '이름을 다시 확인해주세요 (한글/영문만 가능).' };
  if (pwd.length < 4) return { message: '비밀번호는 4자리 이상 입력해주세요.' };

  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_STUDENTS);
  if (findRow_(sheet, id)) return { message: '이미 등록된 학번입니다. 학번을 다시 확인해주세요.' };

  const salt = Utilities.getUuid();
  sheet.appendRow([id, name, salt, hash_(pwd, salt), new Date()]);
  return { message: name + '님, 등록이 완료되었습니다.' };
}

/** ---------- 입/외출/퇴실 처리 ---------- */

function kioskAction(id, pwd, actionType) {
  id = String(id).trim();
  pwd = String(pwd).trim();

  if (checkLock_(id)) {
    return { success: false, message: '비밀번호를 여러 번 틀렸습니다. 5분 후 다시 시도해주세요.' };
  }

  const ss = getSpreadsheet_();
  const studentsSheet = ss.getSheetByName(SHEET_STUDENTS);
  const found = findRow_(studentsSheet, id);
  if (!found) return { success: false, message: '등록되지 않은 학번입니다. 먼저 신규 등록을 해주세요.' };

  const name = found.data[1], salt = found.data[2], storedHash = found.data[3];
  if (hash_(pwd, salt) !== storedHash) {
    registerFail_(id);
    return { success: false, message: '학번 또는 비밀번호가 일치하지 않습니다.' };
  }
  clearFail_(id);

  const stateSheet = ss.getSheetByName(SHEET_STATE);
  const stateRow = findRow_(stateSheet, id);
  const currentStatus = stateRow ? stateRow.data[2] : 'OUT';
  const now = new Date();

  if (actionType === 'IN') {
    if (currentStatus === 'IN') return { success: false, message: '이미 입실 상태입니다.' };
    const inTime = (currentStatus === 'OUTING' && stateRow) ? stateRow.data[3] : now;
    upsertState_(stateSheet, stateRow, id, name, 'IN', inTime, now);
    appendLog_(ss, id, name, 'IN', 'IN');
    return { success: true, message: name + '님, 입실 처리되었습니다.' };
  }
  if (actionType === 'OUTING') {
    if (currentStatus !== 'IN') return { success: false, message: '입실 상태에서만 외출할 수 있습니다.' };
    upsertState_(stateSheet, stateRow, id, name, 'OUTING', stateRow.data[3], now);
    appendLog_(ss, id, name, 'OUTING', 'OUTING');
    return { success: true, message: name + '님, 외출 처리되었습니다.' };
  }
  if (actionType === 'OUT') {
    if (currentStatus !== 'IN' && currentStatus !== 'OUTING') {
      return { success: false, message: '입실 상태가 아닙니다.' };
    }
    const inTime = new Date(stateRow.data[3]);
    const minutes = Math.max(0, Math.round((now - inTime) / 60000));
    upsertState_(stateSheet, stateRow, id, name, 'OUT', '', now);
    appendLog_(ss, id, name, 'OUT', 'OUT', minutes);
    return { success: true, message: name + '님, 퇴실 처리되었습니다. (이번 학습 ' + minutes + '분)' };
  }
  return { success: false, message: '알 수 없는 요청입니다.' };
}

function upsertState_(sheet, stateRow, id, name, status, inTime, lastActionTime) {
  const values = [id, name, status, inTime || '', lastActionTime];
  if (stateRow) sheet.getRange(stateRow.row, 1, 1, values.length).setValues([values]);
  else sheet.appendRow(values);
}

function appendLog_(ss, id, name, action, status, minutes) {
  ss.getSheetByName(SHEET_LOG).appendRow([new Date(), id, name, action, status, minutes || '']);
}

/** ---------- 대시보드 (현재 입실 현황 - 학생도 열람 가능한 화면) ---------- */

function getDashboardData() {
  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_STATE).getDataRange().getValues();
  const status = [];
  for (let i = 1; i < data.length; i++) {
    const id = data[i][0], name = data[i][1], st = data[i][2], inTime = data[i][3];
    if (st === 'IN' || st === 'OUTING') {
      const timeStr = inTime ? Utilities.formatDate(new Date(inTime), 'Asia/Seoul', 'HH:mm') : '';
      status.push({ id: id, name: name, inTime: timeStr, period: st === 'OUTING' ? timeStr + ' (외출중)' : timeStr });
    }
  }
  const props = PropertiesService.getScriptProperties();
  const startIso = props.getProperty(SUPERVISOR_START_PROP);
  return {
    supervisor: props.getProperty(SUPERVISOR_PROP) || '담당교사',
    supervisorActive: !!startIso,
    supervisorStartTime: startIso ? Utilities.formatDate(new Date(startIso), 'Asia/Seoul', 'HH:mm') : '',
    status: status
  };
}

/** ---------- 감독 시작/종료 시각 기록 ---------- */

// 감독교사가 이름을 입력하고 "감독 시작"을 누르면 호출됨. 이미 진행 중인 감독이 있으면
// 실수 방지를 위해 그대로 두고 실패로 응답한다(먼저 종료해야 새로 시작 가능).
function startSupervision(name) {
  name = String(name || '').trim();
  if (!name) return { success: false, message: '감독교사 이름을 입력해주세요.' };
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty(SUPERVISOR_START_PROP)) {
    return { success: false, message: '이미 감독이 진행 중입니다. 먼저 종료해주세요.' };
  }
  props.setProperty(SUPERVISOR_PROP, name);
  props.setProperty(SUPERVISOR_START_PROP, new Date().toISOString());
  return { success: true, name: name };
}

// "감독 종료"를 누르면 호출됨. SupervisorLog 시트에 시작~종료 시각과 소요 분을 기록하고
// 진행중 상태를 지운다(다음 사람이 다시 "감독 시작"을 누를 수 있게).
function endSupervision() {
  const props = PropertiesService.getScriptProperties();
  const name = props.getProperty(SUPERVISOR_PROP);
  const startIso = props.getProperty(SUPERVISOR_START_PROP);
  if (!name || !startIso) return { success: false, message: '진행 중인 감독이 없습니다.' };
  const start = new Date(startIso);
  const end = new Date();
  const minutes = Math.max(0, Math.round((end - start) / 60000));
  const ss = getSpreadsheet_();
  ss.getSheetByName(SHEET_SUPERVISOR_LOG).appendRow([name, start, end, minutes]);
  props.deleteProperty(SUPERVISOR_START_PROP);
  return { success: true, name: name, minutes: minutes };
}

/** ---------- 관리자 전용: 누적 자율학습 시간 랭킹 ---------- */

function getRankingData(token) {
  if (!isAdminToken_(token)) return { error: '관리자 인증이 필요합니다.' };
  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_LOG).getDataRange().getValues();
  const totals = {}; // id -> { id, name, minutes }
  for (let i = 1; i < data.length; i++) {
    const id = data[i][1], name = data[i][2], action = data[i][3], minutes = data[i][5];
    if (action === 'OUT' && minutes) {
      if (!totals[id]) totals[id] = { id: id, name: name, minutes: 0 };
      totals[id].minutes += Number(minutes);
    }
  }
  const ranking = Object.keys(totals).map(function (k) { return totals[k]; })
    .sort(function (a, b) { return b.minutes - a.minutes; })
    .slice(0, 20)
    .map(function (r, i) {
      return { rank: i + 1, id: r.id, name: r.name, hours: Math.floor(r.minutes / 60), mins: r.minutes % 60 };
    });
  return { ranking: ranking, sheetUrl: ss.getUrl() };
}
