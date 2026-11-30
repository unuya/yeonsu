/**************************************************************
 * 연수 이수증 제출 웹앱 - 백엔드 (Google Apps Script)
 *  화면(index.html)은 GitHub Pages에 있고, 이 코드는 구글 시트에 붙어서
 *  이름 목록 제공, 이수증 읽기, 시트 입력을 맡습니다.
 *  - 교직원이 이름(자동 완성)과 이수증을 올리면
 *  - 이수증 글자를 읽어 연수번호를 찾고
 *  - 본인 확인 후 구글 시트에 연수번호·이수증 링크를 입력하고
 *  - 이수증 파일은 드라이브 폴더에 "이름_연수번호" 이름으로 모아 둡니다.
 **************************************************************/

/***** 설정: 필요하면 여기만 고치세요 *****/
const CONFIG = {
  // ※ 이 파일은 공개 저장소에 있으므로 시트 ID와 학교 코드는 비워 두고,
  //    Apps Script 편집기에 붙여 넣은 뒤에만 입력하세요.
  SPREADSHEET_ID: '',               // 비워 두면 이 스크립트가 붙어 있는 시트를 사용
  SHEET_NAME: '이수증 수합 현황',   // 명단이 있는 탭 이름
  HEADER_ROW: 9,                    // 제목(성명, 연수번호 …)이 있는 행

  // 제목 이름 (성명·연수번호 열은 필수, 이수증 열은 없으면 자동으로 만들어짐)
  COL_NAME: '성명',
  COL_NUMBER: '연수번호',
  COL_DONE_DATE: '이수일자',
  COL_STATUS: '제출상태',
  COL_FILE: '이수증',
  STATUS_DONE: '제출',              // 제출하면 제출상태 칸에 들어갈 값

  ROOT_FOLDER_NAME: '연수 이수증',                 // 내 드라이브의 이 폴더에 저장 (없으면 새로 만듦)
  TRAINING_NAME: '직장 내 장애인식개선교육',       // 그 안에 만들어질 하위 폴더

  // true: 이수증에서 입력한 이름을 못 찾으면 제출을 막음
  // false: 제출은 받되 연수번호 칸에 "이름 확인 필요" 메모를 남김 (글자 인식 오류 대비)
  BLOCK_NAME_MISMATCH: false,

  // 이수증인지 확인하는 글자: 이 중 하나라도 있어야 이수증으로 인정
  CERT_WORDS: ['이수증', '수료증', '이수', '수료', '증서', 'certificate'],
  // 이 연수의 이수증인지 확인하는 글자 (띄어쓰기 무시): 하나라도 있어야 인정. 비워 두면 확인 안 함
  TRAINING_WORDS: ['장애인식', '장애인인식'],

  MAX_MB: 10,                       // 올릴 수 있는 파일 최대 크기

  // 학교 코드: 비워 두면 주소를 아는 누구나 사용 가능.
  // 값을 넣으면(예: '1234') 교직원이 처음 한 번 이 코드를 입력해야 명단을 보고 제출할 수 있음.
  ACCESS_CODE: '',

  STATUS_NONE: '미제출'             // 이수증을 지우면 제출상태 칸에 들어갈 값
};

/***** API: GitHub Pages 화면이 여기로 요청을 보냄 *****/
function doGet(e) {
  const p = (e && e.parameter) || {};
  return respond_(() => {
    if (p.action === 'names') {
      checkCode_(p.code);
      return { names: getNames() };
    }
    return { message: '연수 이수증 API가 동작 중이에요.' };
  });
}

function doPost(e) {
  return respond_(() => {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    checkCode_(body.code);
    if (body.action === 'analyze') return analyzeCertificate(body);
    if (body.action === 'confirm') return confirmSubmission(body.token, body.number, body.doneDate);
    throw new Error('알 수 없는 요청이에요.');
  });
}

function respond_(fn) {
  let out;
  try {
    out = Object.assign({ ok: true }, fn());
  } catch (err) {
    out = { ok: false, error: String(err && err.message ? err.message : err), needCode: !!(err && err.needCode) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function checkCode_(code) {
  if (!CONFIG.ACCESS_CODE) return;
  if (String(code || '').trim() !== String(CONFIG.ACCESS_CODE)) {
    const err = new Error('학교 코드가 맞지 않아요.');
    err.needCode = true;
    throw err;
  }
}

/***** 처음 한 번 실행: 권한 허용 + 열·폴더 만들기 *****/
function setup() {
  const sh = getSheet_();
  getColumns_(sh, true);
  getTrainingFolder_();
  getPendingFolder_();
  Logger.log('준비 완료! 명단 인원: ' + getNames().length + '명');
}

/***** 시트 메뉴: 시트를 열면 위쪽 메뉴 줄 끝(도움말 옆)에 '연수 이수증' 메뉴가 생김 *****/
function onOpenMenu() {
  SpreadsheetApp.getUi().createMenu('연수 이수증')
    .addItem('지운 이수증 지금 반영하기', 'syncDeletedFilesWithAlert')
    .addToUi();
}

/***** 처음 한 번 실행: 5분마다 '지운 이수증 반영' + 시트 메뉴 설치 *****/
function installTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => ['syncDeletedFiles', 'onOpenMenu'].indexOf(t.getHandlerFunction()) !== -1)
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncDeletedFiles').timeBased().everyMinutes(5).create();
  // 시트를 열 때 '연수 이수증' 메뉴 만들기
  ScriptApp.newTrigger('onOpenMenu').forSpreadsheet(getSheet_().getParent()).onOpen().create();
  Logger.log('자동 반영 설정 완료: 5분마다 확인해요. 지금 반영된 행: ' + syncDeletedFiles() + '개');
}

function syncDeletedFilesWithAlert() {
  const n = syncDeletedFiles();
  SpreadsheetApp.getUi().alert(n ? n + '명의 제출 기록을 미제출로 되돌렸어요.' : '지워진 이수증이 없어요.');
}

/***** 드라이브에서 이수증을 지우면(휴지통 포함) 그 행을 미제출로 되돌림 *****/
function syncDeletedFiles() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return 0;
  let changed = 0;
  try {
    const sh = getSheet_();
    const cols = getColumns_(sh, false);
    if (!cols.file) return 0;
    const n = sh.getLastRow() - CONFIG.HEADER_ROW;
    if (n <= 0) return 0;
    const links = sh.getRange(CONFIG.HEADER_ROW + 1, cols.file, n, 1).getRichTextValues();
    links.forEach((r, i) => {
      const id = fileIdFromUrl_(r[0] && r[0].getLinkUrl());
      if (!id) return;                                  // 링크가 없는 행은 건너뜀
      if (!isFileDeleted_(id)) return;
      const row = CONFIG.HEADER_ROW + 1 + i;
      sh.getRange(row, cols.number).clearContent().setNote('');
      if (cols.doneDate) sh.getRange(row, cols.doneDate).clearContent();
      if (cols.status) sh.getRange(row, cols.status).setValue(CONFIG.STATUS_NONE);
      sh.getRange(row, cols.file).clearContent();
      changed++;
    });
  } finally {
    lock.releaseLock();
  }
  return changed;
}

function isFileDeleted_(id) {
  try {
    return DriveApp.getFileById(id).isTrashed();
  } catch (e) {
    // 완전히 지워진 파일만 '삭제됨'으로 봄. 잠깐의 오류로 기록이 지워지지 않게 함
    return /not found|no item|찾을 수 없|존재하지/i.test(String(e && e.message));
  }
}

/***** 자동 완성용 이름 목록 *****/
function getNames() {
  const sh = getSheet_();
  const cols = getColumns_(sh, false);
  const n = sh.getLastRow() - CONFIG.HEADER_ROW;
  if (n <= 0) return [];
  const names = sh.getRange(CONFIG.HEADER_ROW + 1, cols.name, n, 1).getValues()
    .map(r => clean_(r[0]))
    .filter(Boolean);
  return Array.from(new Set(names)).sort((a, b) => a.localeCompare(b, 'ko'));
}

/***** 1단계: 이수증 읽기 *****/
function analyzeCertificate(payload) {
  const name = clean_(payload && payload.name);
  if (!name) throw new Error('이름을 입력해 주세요.');

  const sh = getSheet_();
  const cols = getColumns_(sh, false);
  const rows = findRows_(sh, cols, name);
  if (rows.length === 0) throw new Error('명단에 없는 이름이에요. 목록에서 골라 주세요.');
  if (rows.length > 1) throw new Error('같은 이름이 명단에 여러 명 있어요. 담당자에게 알려 주세요.');

  const mime = String(payload.mimeType || '');
  if (!/^(application\/pdf|image\/(jpeg|png|gif|webp|bmp))$/.test(mime)) {
    throw new Error('PDF 또는 사진 파일(JPG, PNG)만 올릴 수 있어요.');
  }
  const bytes = Utilities.base64Decode(String(payload.data || ''));
  if (bytes.length === 0) throw new Error('파일이 비어 있어요.');
  if (bytes.length > CONFIG.MAX_MB * 1024 * 1024) {
    throw new Error('파일이 너무 커요. ' + CONFIG.MAX_MB + 'MB 이하로 올려 주세요.');
  }

  const stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd_HHmmss');
  const ext = extOf_(payload.fileName, mime);
  const blob = Utilities.newBlob(bytes, mime, name + '_' + stamp + ext);
  const file = getPendingFolder_().createFile(blob);

  let text = '';
  try {
    text = ocr_(file.getBlob());
  } catch (e) {
    text = ''; // 글자 인식에 실패해도 직접 입력으로 진행
  }

  // 이수증이 맞는지 확인: 아니면 파일을 지우고 반려
  const reason = checkCertificate_(text);
  if (reason) {
    file.setTrashed(true);
    return { rejected: true, reason: reason };
  }

  const nameFound = text.replace(/\s+/g, '').indexOf(name.replace(/\s+/g, '')) !== -1;
  if (CONFIG.BLOCK_NAME_MISMATCH && !nameFound) {
    file.setTrashed(true);
    return { blocked: true };
  }

  // 이미 제출한 기록이 있으면 알려 주기 (다시 제출하면 이전 이수증은 지워짐)
  const row = rows[0];
  const prevLink = cols.file ? linkedFileId_(sh.getRange(row, cols.file)) : '';
  const prevNumber = clean_(sh.getRange(row, cols.number).getDisplayValue());

  const token = Utilities.getUuid();
  CacheService.getScriptCache().put(
    'p_' + token,
    JSON.stringify({ fileId: file.getId(), name: name, nameFound: nameFound, ext: ext }),
    21600 // 6시간 안에 확인해야 함
  );

  return {
    blocked: false,
    token: token,
    nameFound: nameFound,
    candidates: extractNumbers_(text),
    doneDate: extractDoneDate_(text),
    readOk: text.trim().length > 0,
    previous: (prevLink || prevNumber) ? { number: prevNumber } : null
  };
}

/***** 2단계: 확인한 번호로 시트에 입력 *****/
function confirmSubmission(token, number, doneDate) {
  const cache = CacheService.getScriptCache();
  const raw = cache.get('p_' + String(token || ''));
  if (!raw) throw new Error('확인 시간이 지났어요. 처음부터 다시 올려 주세요.');
  const p = JSON.parse(raw);

  number = String(number || '').replace(/\s+/g, ' ').trim();
  if (!number) throw new Error('연수번호를 입력해 주세요.');
  if (number.length > 60) throw new Error('연수번호가 너무 길어요. 다시 확인해 주세요.');
  const done = parseDate_(doneDate);
  if (String(doneDate || '').trim() && !done) throw new Error('이수일자를 2026-11-30 형식으로 입력해 주세요.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet_();
    const cols = getColumns_(sh, true);
    const rows = findRows_(sh, cols, p.name);
    if (rows.length !== 1) throw new Error('명단에서 이름을 찾지 못했어요. 담당자에게 알려 주세요.');
    const row = rows[0];

    // 이전에 제출한 이수증 (새 이수증을 연결한 뒤 지움)
    const oldFileId = linkedFileId_(sh.getRange(row, cols.file));

    // 파일 정리: "이름_연수번호.pdf"로 바꿔서 연수 폴더로 옮기기
    const file = DriveApp.getFileById(p.fileId);
    file.setName(p.name + '_' + number.replace(/[\\/:*?"<>|]/g, '-') + p.ext);
    file.moveTo(getTrainingFolder_());

    // 시트 입력 (이전 제출 파일은 지우지 않고 링크만 새 파일로 바뀜)
    const safeNumber = /^[=+\-@]/.test(number) ? "'" + number : number;
    const numCell = sh.getRange(row, cols.number);
    numCell.setNumberFormat('@').setValue(safeNumber);
    numCell.setNote(p.nameFound ? '' : '이름 확인 필요: 이수증에서 "' + p.name + '" 이름을 찾지 못했어요.');
    if (cols.doneDate && done) sh.getRange(row, cols.doneDate).setValue(done).setNumberFormat('yyyy-mm-dd');
    if (cols.status) sh.getRange(row, cols.status).setValue(CONFIG.STATUS_DONE);
    sh.getRange(row, cols.file).setRichTextValue(
      SpreadsheetApp.newRichTextValue().setText('이수증 보기').setLinkUrl(file.getUrl()).build()
    );

    // 재제출이면 이전 이수증은 휴지통으로 (30일 안에는 드라이브 휴지통에서 되살릴 수 있음)
    if (oldFileId && oldFileId !== p.fileId) {
      try { DriveApp.getFileById(oldFileId).setTrashed(true); } catch (e) { /* 이미 지워졌으면 무시 */ }
    }

    cache.remove('p_' + token);
  } finally {
    lock.releaseLock();
  }
  return { name: p.name, number: number };
}

/***** 글자 인식 (구글 드라이브 OCR) *****/
function ocr_(blob) {
  const doc = Drive.Files.create(
    { name: 'ocr_temp_' + Date.now(), mimeType: MimeType.GOOGLE_DOCS },
    blob,
    { ocrLanguage: 'ko' }
  );
  try {
    return DocumentApp.openById(doc.id).getBody().getText();
  } finally {
    DriveApp.getFileById(doc.id).setTrashed(true);
  }
}

/***** 연수번호 후보 찾기 *****/
function extractNumbers_(text) {
  const t = String(text || '').replace(/[–—−‐]/g, '-');
  const patterns = [
    // "연수번호: 2026-00123", "이수번호 A12345" 처럼 이름표가 붙은 번호
    /(?:연수|이수증?|증서|발급|수료증?|문서)\s*번\s*호\s*[:：.]?\s*([A-Za-z0-9][A-Za-z0-9_]*(?:\s*-\s*[A-Za-z0-9가-힣]+)*)/g,
    // "제 2026-충남-00123 호"
    /제\s*([A-Za-z0-9가-힣]+(?:\s*-\s*[A-Za-z0-9가-힣]+)*)\s*호/g,
    // 하이픈이 들어간 번호 "2026-00123"
    /(\d{4}\s*-\s*[A-Za-z0-9가-힣]+(?:\s*-\s*[A-Za-z0-9가-힣]+)*)/g
  ];
  const out = [];
  patterns.forEach(re => {
    let m;
    while ((m = re.exec(t)) !== null) {
      const v = m[1].replace(/\s+/g, '');
      if (!/\d/.test(v)) continue;                         // 숫자가 없으면 제외
      if (v.length < 3 || v.length > 40) continue;
      if (/^\d{4}-\d{1,2}-\d{1,2}$/.test(v)) continue;     // 날짜 제외
      if (out.indexOf(v) === -1) out.push(v);
    }
  });
  return out.slice(0, 5);
}

/***** 이수일자 찾기 *****/
function extractDoneDate_(text) {
  const t = String(text || '');
  const D = '(\\d{4})\\s*[.\\-/년]\\s*(\\d{1,2})\\s*[.\\-/월]\\s*(\\d{1,2})\\s*일?';
  const fmt = m => m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  // 1) "이수일자 2026. 11. 3." 처럼 이름표가 붙은 날짜
  let m = new RegExp('(?:이수|수료|교육|연수)\\s*(?:일자|일)\\s*[:：]?\\s*' + D).exec(t);
  if (m) return fmt(m);
  // 2) "2026.11.01 ~ 2026.11.30" 처럼 기간이면 끝나는 날
  m = new RegExp(D + '\\s*[~∼\\-–]\\s*' + D).exec(t);
  if (m) return fmt([null, m[4], m[5], m[6]]);
  // 3) 그 밖에는 가장 늦은 날짜
  const all = [];
  const re = new RegExp(D, 'g');
  while ((m = re.exec(t)) !== null) {
    const v = fmt(m);
    if (parseDate_(v)) all.push(v);
  }
  all.sort();
  return all.length ? all[all.length - 1] : '';
}

function parseDate_(v) {
  const m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(String(v || '').trim());
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return (d.getMonth() === Number(m[2]) - 1 && d.getDate() === Number(m[3])) ? d : null;
}

/***** 이수증 확인: 문제가 있으면 반려 사유를, 괜찮으면 빈 문자열을 돌려줌 *****/
function checkCertificate_(text) {
  const t = String(text || '').replace(/\s+/g, '').toLowerCase();
  if (!t) {
    return '파일에서 글자를 읽지 못해 이수증인지 확인할 수 없어요. 연수원에서 받은 PDF 원본이나 선명한 사진으로 다시 올려 주세요.';
  }
  const hasAny = words => words.some(w => t.indexOf(String(w).replace(/\s+/g, '').toLowerCase()) !== -1);
  if (!hasAny(CONFIG.CERT_WORDS)) {
    return '올린 파일이 이수증이 아닌 것 같아요. 이수증 파일을 올려 주세요.';
  }
  if (CONFIG.TRAINING_WORDS.length && !hasAny(CONFIG.TRAINING_WORDS)) {
    return "'" + CONFIG.TRAINING_NAME + "' 이수증이 아닌 것 같아요. 이 연수의 이수증을 올려 주세요.";
  }
  return '';
}

function fileIdFromUrl_(url) {
  const m = url && /\/d\/([A-Za-z0-9_-]+)/.exec(url);
  return m ? m[1] : '';
}

function linkedFileId_(range) {
  const rt = range.getRichTextValue();
  return fileIdFromUrl_(rt && rt.getLinkUrl());
}

/***** 도우미 함수 *****/
function getSheet_() {
  const ss = CONFIG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('시트를 찾지 못했어요. CONFIG.SPREADSHEET_ID에 시트 ID를 넣어 주세요.');
  const sh = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sh) throw new Error("'" + CONFIG.SHEET_NAME + "' 탭을 찾지 못했어요.");
  return sh;
}

function getColumns_(sh, create) {
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(CONFIG.HEADER_ROW, 1, 1, lastCol).getValues()[0].map(h => clean_(h));
  let next = headers.reduce((m, h, i) => (h ? i + 1 : m), 0) + 1;
  // [열 키, 제목, 필수 여부, 없으면 만들지]
  const want = [
    ['name', CONFIG.COL_NAME, true, false],
    ['number', CONFIG.COL_NUMBER, true, false],
    ['doneDate', CONFIG.COL_DONE_DATE, false, false],
    ['status', CONFIG.COL_STATUS, false, false],
    ['file', CONFIG.COL_FILE, false, true]
  ];
  const cols = {};
  want.forEach(([k, title, required, autoCreate]) => {
    const i = headers.indexOf(title);
    if (i !== -1) { cols[k] = i + 1; return; }
    if (required) {
      throw new Error(CONFIG.HEADER_ROW + "행에서 '" + title + "' 제목을 찾지 못했어요.");
    }
    if (create && autoCreate) {
      sh.getRange(CONFIG.HEADER_ROW, next).setValue(title);
      cols[k] = next++;
    } else {
      cols[k] = null;
    }
  });
  return cols;
}

function findRows_(sh, cols, name) {
  const n = sh.getLastRow() - CONFIG.HEADER_ROW;
  if (n <= 0) return [];
  const vals = sh.getRange(CONFIG.HEADER_ROW + 1, cols.name, n, 1).getValues();
  const rows = [];
  vals.forEach((r, i) => { if (clean_(r[0]) === name) rows.push(CONFIG.HEADER_ROW + 1 + i); });
  return rows;
}

function getRootFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('ROOT_FOLDER_ID');
  if (id) {
    try {
      const f = DriveApp.getFolderById(id);
      if (!f.isTrashed()) return f;
    } catch (e) { /* 폴더가 지워졌으면 새로 만듦 */ }
  }
  // 이미 만들어 둔 같은 이름의 폴더가 있으면 그 폴더를 사용
  const me = Session.getEffectiveUser().getEmail();
  const it = DriveApp.getFoldersByName(CONFIG.ROOT_FOLDER_NAME);
  let f = null;
  while (it.hasNext()) {
    const c = it.next();
    if (c.isTrashed()) continue;
    let owner = '';
    try { owner = c.getOwner() ? c.getOwner().getEmail() : ''; } catch (e) {}
    if (!owner || owner === me) { f = c; break; }
  }
  if (!f) f = DriveApp.createFolder(CONFIG.ROOT_FOLDER_NAME);
  props.setProperty('ROOT_FOLDER_ID', f.getId());
  return f;
}

function getSubFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function getTrainingFolder_() { return getSubFolder_(getRootFolder_(), CONFIG.TRAINING_NAME); }
function getPendingFolder_() { return getSubFolder_(getRootFolder_(), '_확인 대기'); }

function clean_(v) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim(); }

function extOf_(fileName, mime) {
  const m = String(fileName || '').match(/\.[A-Za-z0-9]{2,5}$/);
  if (m) return m[0].toLowerCase();
  return { 'application/pdf': '.pdf', 'image/jpeg': '.jpg', 'image/png': '.png' }[mime] || '';
}
