/**
 * 전남광주교육 동행 창간호 투고 허브 - 데이터 창구(API)
 * '동행 투고 허브 관리 시트'에서 확장 프로그램 > Apps Script 에 붙여 넣어 사용합니다.
 * 화면(index.html)은 GitHub Pages에 있고, 이 스크립트는 JSON만 돌려줍니다.
 *
 * 호출 예
 *   .../exec?action=config
 *   .../exec?action=offices
 *   .../exec?action=find&name=홍길동
 */

var SHEET_MAIN = '원고목록';
var SHEET_MEMO = '검토의견';
var SHEET_CONF = '설정';
var CACHE_SEC = 300; // 5분 캐시. 시트를 고친 뒤 바로 반영하려면 clearCache()를 실행하세요.

function doGet(e) {
  var p = (e && e.parameter) || {};
  var out;
  try {
    switch (p.action) {
      case 'config':  out = { ok: true, data: getConfig() }; break;
      case 'offices': out = { ok: true, data: getOffices() }; break;
      case 'find':    out = findByName(p.name); break;
      default:        out = { ok: true, data: 'donghaeng-hub api' };
    }
  } catch (err) {
    out = { ok: false, message: '서버 오류가 발생했습니다. 잠시 후 다시 시도해 주세요.' };
    console.error(err);
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

/** 첫 화면 설정값 */
function getConfig() {
  var c = loadData_().config;
  return {
    deadline: c['마감일'] || '',
    email: c['받는 메일'] || '',
    subjectTemplate: c['메일 제목 양식'] || '[동행 수정고] {소속}_{이름}',
    officeGuideUrl: c['지원청 공통 안내 문서'] || '',
    fileRule: c['파일명 규칙'] || '',
    contact: c['문의'] || ''
  };
}

/** 지원청 원고 전체 (지원청끼리는 서로 열람) */
function getOffices() {
  var d = loadData_();
  return d.rows.filter(function (r) { return r['구분'] === '지원청'; })
    .map(function (r) { return toPublic_(r, d.memos); });
}

/** 개별 투고자: 이름이 일치하는 원고만 돌려줍니다. */
function findByName(name) {
  var key = normName_(name);
  if (key.length < 2) return { ok: false, message: '이름을 두 글자 이상 입력해 주세요.' };
  var d = loadData_();
  var found = d.rows.filter(function (r) {
    if (r['구분'] !== '개별' || !r['집필자']) return false;
    return String(r['집필자']).split(/[·,、\/\s]+/).some(function (n) { return normName_(n) === key; });
  });
  if (!found.length) {
    return { ok: false, message: '입력하신 이름으로 등록된 원고를 찾지 못했습니다. 이름을 다시 확인하시거나 담당 연구사에게 문의해 주세요.' };
  }
  return { ok: true, data: found.map(function (r) { return toPublic_(r, d.memos); }) };
}

/** 시트를 고친 뒤 바로 반영하고 싶을 때 편집기에서 실행 */
function clearCache() {
  CacheService.getScriptCache().removeAll(['hubData']);
}

/** 배포 전 점검용: 편집기에서 실행하면 실행 로그에 결과가 나옵니다. */
function testApi() {
  console.log(JSON.stringify(getConfig()));
  console.log('지원청 ' + getOffices().length + '개');
  console.log(JSON.stringify(findByName('김소라')).slice(0, 300));
}

// ---------- 내부 함수 ----------

function normName_(s) {
  return String(s || '').replace(/\s+/g, '').trim();
}

function toPublic_(r, memos) {
  return {
    id: r['원고번호'],
    type: r['구분'],
    section: r['꼭지'],
    org: r['소속'],
    author: r['집필자'],
    title: r['원고 제목'],
    file1: r['검토본 파일명'], link1: r['검토본 링크'],
    file2: r['검토본2 파일명'], link2: r['검토본2 링크'],
    form: r['의견 형태'],
    status: r['상태'],
    note: publicNote_(r['비고']),
    submitted: r['수정고 제출'] === true,
    memos: memos[r['원고번호']] || []
  };
}

/** 비고 가운데 투고자에게 보여 줄 내용만 남깁니다. */
function publicNote_(s) {
  s = String(s || '');
  var keep = [];
  var m = s.match(/PDF [0-9~]+쪽/);
  if (m) keep.push(m[0]);
  if (s.indexOf('목차·구조 보완 대상') >= 0) keep.push('목차·구조 보완 대상');
  if (s.indexOf('검토본 2개') >= 0) keep.push('검토본이 2개입니다');
  return keep.join(' · ');
}

function loadData_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('hubData');
  if (hit) return JSON.parse(hit);

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var main = ss.getSheetByName(SHEET_MAIN).getDataRange().getValues();
  var head = main.shift();
  var rows = main.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    var o = {};
    head.forEach(function (h, i) { o[h] = (r[i] instanceof Date) ? '' : r[i]; });
    return o;
  });

  var memoVals = ss.getSheetByName(SHEET_MEMO).getDataRange().getValues();
  memoVals.shift();
  var memos = {};
  memoVals.forEach(function (m) {
    if (!m[0]) return;
    (memos[m[0]] = memos[m[0]] || []).push({ kind: String(m[1]), where: String(m[3]), text: String(m[4]) });
  });

  var conf = {};
  ss.getSheetByName(SHEET_CONF).getDataRange().getValues().forEach(function (r) {
    if (r[0]) conf[r[0]] = r[1];
  });

  var data = { rows: rows, memos: memos, config: conf };
  var json = JSON.stringify(data);
  if (json.length < 95000) cache.put('hubData', json, CACHE_SEC);
  return data;
}
