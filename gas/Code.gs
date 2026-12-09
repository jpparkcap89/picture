/**
 * 우리 반 네컷 — 백엔드 (구글 앱스 스크립트)
 * 구글 시트에 붙여서 씁니다: 확장 프로그램 → Apps Script → 이 코드 붙여넣기
 *
 *  · '설정' 시트 : 행사명, 하단문구, 업로드코드, 링크공유, 폴더ID
 *  · '기록' 시트 : 올라온 사진 목록 (시간, 학급, 이름, 모양, 글씨, 파일, 링크)
 *  · 사진은 드라이브 '우리 반 네컷 사진' 폴더 아래 날짜별 폴더에 저장됩니다.
 *
 * 처음 한 번: 편집기 위쪽에서 setup 함수를 골라 ▶ 실행 → 권한 허용
 * 배포: 배포 → 새 배포 → 유형 '웹 앱' → 실행: 나 / 액세스: 모든 사용자 → 주소(…/exec) 복사
 * 단독 실행: Index.html 파일도 함께 넣으면 웹 앱 주소(…/exec)만 열어도 사진관 화면이 떠요 (깃허브 불필요)
 */

const SHEET_SETTINGS = '설정';
const SHEET_LOG = '기록';
const MAX_BYTES = 15 * 1024 * 1024; // 사진 한 장 최대 15MB
// '인생 네컷' 구글 시트 ID — 시트에 붙은 스크립트면 그 시트를 먼저 써요.
// (시트를 '사본 만들기'로 복사하면 스크립트도 따라오고, 복사한 시트를 자동으로 씁니다)
const SHEET_ID = '1IMlUiYbTqjbAewd2_KHa_-R3T3pO8Ktv1o4_bGHrOzk';
function ss_() { return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SHEET_ID); }

/** 처음 한 번 실행: 시트와 드라이브 폴더를 만들어요 */
function setup() {
  const ss = ss_();

  let set = ss.getSheetByName(SHEET_SETTINGS);
  if (!set) {
    set = ss.insertSheet(SHEET_SETTINGS);
    set.getRange(1, 1, 1, 3).setValues([['항목', '값', '설명']]);
    set.getRange(2, 1, 4, 3).setValues([
      ['행사명', '', '화면 위쪽과 사진 아래 기본 글씨로 쓰여요 (비우면 \'우리 반 네컷\')'],
      ['하단문구', '', '사진 아래 날짜 옆에 작게 들어가요 (비워도 돼요)'],
      ['업로드코드', '', '값을 넣으면 학생이 이 코드를 알아야 올릴 수 있어요'],
      ['링크공유', 'TRUE', 'TRUE면 링크가 있는 사람은 볼 수 있어요 (QR로 받기). FALSE면 선생님만 봐요']
    ]);
    set.getRange('1:1').setFontWeight('bold').setBackground('#e8eefc');
    set.setColumnWidth(1, 120); set.setColumnWidth(2, 260); set.setColumnWidth(3, 420);
    set.setFrozenRows(1);
  }

  let log = ss.getSheetByName(SHEET_LOG);
  if (!log) {
    log = ss.insertSheet(SHEET_LOG);
    log.getRange(1, 1, 1, 9).setValues([['올린 시각', '학급', '이름/모둠', '모양', '프레임색', '아래 글씨', '파일 이름', '링크', '파일ID']]);
    log.getRange('1:1').setFontWeight('bold').setBackground('#e8eefc');
    log.setFrozenRows(1);
    log.setColumnWidth(1, 150); log.setColumnWidth(8, 320);
  }

  const folder = getRootFolder_();
  const def = ss.getSheetByName('시트1');
  if (def && ss.getSheets().length > 2 && def.getLastRow() === 0) ss.deleteSheet(def);

  Logger.log('준비 완료! 사진 폴더: ' + folder.getUrl());
}

/** 화면에 필요한 설정 (google.script.run 과 ?action=config 둘 다 써요) */
function getConfig() {
  const s = getSettings_();
  return {
    ok: true,
    eventName: String(s['행사명'] || ''),
    footer: String(s['하단문구'] || ''),
    requireCode: String(s['업로드코드'] || '').trim() !== ''
  };
}

/**
 * GET
 *  - 주소만 열면: 네컷 사진관 화면(Index.html)을 보여 줘요 → 구글 시트·앱스 스크립트만으로 실행
 *  - ?action=config : 깃허브 화면이 쓰는 설정 JSON
 */
function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (!action) {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('우리 반 네컷 · 추억 사진관')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
  }
  try {
    if (action === 'config') return json_(getConfig());
    return json_({ ok: true, message: '우리 반 네컷 웹 앱이 동작 중이에요.' });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

/** POST : 깃허브 화면에서 사진을 올릴 때 */
function doPost(e) {
  let data;
  try { data = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return json_({ ok: false, error: '요청 형식이 올바르지 않아요' }); }
  if (data.action !== 'upload') return json_({ ok: false, error: '알 수 없는 요청이에요' });
  return json_(uploadPhoto(data));
}

/** 사진을 드라이브에 저장하고 시트에 기록해요 (google.script.run 에서도 불러요) */
function uploadPhoto(data) {
  data = data || {};
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);

    const s = getSettings_();
    const code = String(s['업로드코드'] || '').trim();
    if (code && String(data.code || '').trim() !== code) {
      return ({ ok: false, error: '우리 반 코드가 맞지 않아요' });
    }

    const m = /^data:(image\/(?:jpeg|png));base64,(.+)$/.exec(String(data.image || ''));
    if (!m) return ({ ok: false, error: '사진 형식이 올바르지 않아요' });
    const bytes = Utilities.base64Decode(m[2]);
    if (bytes.length > MAX_BYTES) return ({ ok: false, error: '사진이 너무 커요' });

    const ext = m[1] === 'image/png' ? '.png' : '.jpg';
    const name = clean_(data.fileName, 60).replace(/\.(jpe?g|png)$/i, '') || ('네컷_' + Date.now());
    const prefix = [clean_(data.className, 20), clean_(data.who, 20)].filter(String).join('_');
    const fileName = (prefix ? prefix + '_' : '') + name + ext;

    const day = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const folder = getChildFolder_(getRootFolder_(), day);
    const file = folder.createFile(Utilities.newBlob(bytes, m[1], fileName));
    file.setDescription('우리 반 네컷 · ' + [data.className, data.who, data.caption].filter(Boolean).join(' · '));

    if (String(s['링크공유']).toUpperCase() !== 'FALSE') {
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
      catch (shareErr) {
        // 학교 도메인 정책으로 외부 공유가 막힌 경우: 도메인 안에서만 공유 시도
        try { file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) {}
      }
    }

    const url = file.getUrl();
    ss_().getSheetByName(SHEET_LOG).appendRow([
      new Date(), clean_(data.className, 20), clean_(data.who, 20), clean_(data.layout, 10),
      clean_(data.frame, 10), clean_(data.caption, 40), fileName, url, file.getId()
    ]);

    return ({ ok: true, url: url, id: file.getId(), name: fileName });
  } catch (err) {
    return ({ ok: false, error: '저장 중 문제가 생겼어요: ' + String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* ───────── 도우미 ───────── */
function getSettings_() {
  const sh = ss_().getSheetByName(SHEET_SETTINGS);
  if (!sh) throw new Error('setup 함수를 먼저 실행해 주세요');
  const rows = sh.getDataRange().getValues();
  const out = {};
  rows.slice(1).forEach(function (r) { if (r[0]) out[String(r[0]).trim()] = r[1]; });
  return out;
}

function getRootFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) {
    try {
      const f = DriveApp.getFolderById(id);
      // 복사본에서 원래 선생님 폴더를 쓰지 않도록, 내 폴더일 때만 써요
      if (!f.isTrashed() && f.getOwner() && f.getOwner().getEmail() === Session.getEffectiveUser().getEmail()) return f;
    } catch (e) {}
  }
  const folder = DriveApp.createFolder('우리 반 네컷 사진');
  props.setProperty('FOLDER_ID', folder.getId());
  return folder;
}

function getChildFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\\/:*?"<>|\r\n\t]/g, ' ').trim().slice(0, max);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
