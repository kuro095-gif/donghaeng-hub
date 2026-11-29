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

// =====================================================================
//  드라이브 자동 동기화 (한 시간마다)
//  - 장학사님 드라이브의 두 폴더(우리동네교육지원청, 일반원고)를 확인해
//    새 파일·바뀐 파일을 원고목록에 연결하고, HWPX 메모·빨간 글씨를 검토의견에 넣습니다.
//  - 처음 한 번: 편집기에서 setupHourlySync 를 실행하면 매시간 실행이 등록되고 바로 한 번 돕니다.
//  - 처리 기록은 '동기화' 탭에 남습니다. 같은 파일은 수정되기 전까지 다시 처리하지 않습니다.
// =====================================================================

var SYNC_FOLDERS = [
  { id: '1ftFfyR2lO5SBkX4rj9nUXwOxgV-RF_JK', type: '지원청' }, // 우리동네교육지원청
  { id: '1P9_DemYxi_ouu9z_EBrDLFvqqqev4ItX', type: '개별' }    // 일반원고
];
var SHEET_SYNC = '동기화';
var SYNC_TIME_LIMIT_MS = 4.5 * 60 * 1000; // 6분 실행 제한 전에 멈추고 다음 시간에 이어서 처리
var RED_COLORS = ['#FF0000', '#C00000', '#0000FF', '#E00000', '#FF3300'];
var RED_NOTE = '빨간 글씨로 표시된 부분입니다. 맞춤법·띄어쓰기·표현을 확인해 주세요.';
var MANUAL_KIND = '편집위원 의견';   // 시트에 직접 입력한 의견 (자동 동기화가 지우지 않음)
var TABLE_KIND = '편집위원 의견표';  // 원고 끝 의견표에서 자동으로 뽑은 의견 (파일이 바뀌면 다시 뽑음)

/** 처음 한 번 실행: 매시간 syncDrive 등록 + 즉시 1회 실행 */
function setupHourlySync() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncDrive') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('syncDrive').timeBased().everyHours(1).create();
  syncDrive();
}

/**
 * 한 번만 실행: 처리 기록을 비우고 모든 원고를 처음부터 다시 읽습니다.
 * (의견표 읽기 기능을 넣은 뒤, 예전에 처리한 원고의 의견표도 뽑기 위해 사용)
 * 원고가 많으면 4~5분 뒤 멈추고, 남은 원고는 매시간 동기화가 이어서 처리합니다.
 * 바로 끝내고 싶으면 실행이 끝난 뒤 syncDrive 를 한 번 더 실행하세요.
 */
function resyncAll() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var log = getSyncSheet_(ss);
  if (log.getLastRow() > 1) log.getRange(2, 1, log.getLastRow() - 1, log.getLastColumn()).clearContent();
  syncDrive();
}

/** 매시간 자동 실행되는 동기화 */
function syncDrive() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  var started = Date.now();
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var log = getSyncSheet_(ss);
    var done = {};
    log.getDataRange().getValues().slice(1).forEach(function (r) { if (r[0]) done[r[0]] = String(r[4]); });

    // 1) 처리할 파일 모으기 (새 파일이거나 수정된 파일)
    var todo = [];
    SYNC_FOLDERS.forEach(function (f) {
      var it = DriveApp.getFolderById(f.id).getFiles();
      while (it.hasNext()) {
        var file = it.next();
        if (file.isTrashed()) continue;
        var info = parseFileName_(file.getName(), f.type);
        if (!info) continue;
        var updated = file.getLastUpdated().toISOString();
        if (done[file.getId()] === updated) continue;
        todo.push({ file: file, info: info, updated: updated });
      }
    });
    todo.sort(function (a, b) { return a.updated < b.updated ? -1 : 1; }); // 오래된 것부터 → 최신 파일이 마지막에 덮어씀

    // 2) 하나씩 처리
    var changed = 0;
    for (var i = 0; i < todo.length; i++) {
      if (Date.now() - started > SYNC_TIME_LIMIT_MS) break;
      var t = todo[i];
      var res = processFile_(ss, t.file, t.info);
      writeSyncLog_(log, t.file, t.info, t.updated, res);
      changed++;
    }
    if (changed) clearCache();
  } finally {
    lock.releaseLock();
  }
}

/** 파일명에서 원고번호와 칸(검토본1/2)을 읽습니다. 번호가 없거나 묶음 PDF면 null */
function parseFileName_(name, folderType) {
  if (/^청\d{2}\s*-\s*청\d{2}/.test(name)) return null; // 청01-청07 묶음 PDF는 분할본을 따로 씀
  var ext = (name.match(/\.(hwpx|hwp|pdf)$/i) || [])[1];
  if (!ext) return null;
  var id = null, m, kihoek = null;
  if ((m = name.match(/^청(\d{2})[_\s-]/))) id = '청' + m[1];
  else if ((m = name.match(/^00-기획(\d+)/))) id = '기획' + m[1];
  else if ((kihoek = matchKihoek_(name))) id = kihoek.id; // 00_기획_교육감_격려사_검토의견 등 (번호 없는 기획 원고)
  else if ((m = name.match(/^(\d{2})_/))) id = '일반' + m[1];
  if (!id) return null;
  return {
    id: id,
    type: id.indexOf('청') === 0 ? '지원청' : '개별',
    // 두 번째 칸: '검토본2' 파일, 원고와 따로 온 지원청 '…_1차검토의견' 파일.
    // 기획 원고의 '…_검토의견'은 그 자체가 검토본이라 첫 번째 칸.
    slot: (/검토본\s*2/.test(name) || (/^청\d{2}/.test(name) && /검토\s*의견/.test(name))) ? 2 : 1,
    ext: ext.toLowerCase(),
    name: name,
    kihoek: kihoek
  };
}

/** 번호 없는 기획 원고(격려사·발간사·창간호 소개). 파일 하나씩 따로 줄을 씁니다. */
var KIHOEK_FILES = [
  { re: /격려사/,           id: '기획-격려사', org: '전남광주통합특별시교육청', author: '김대중' },
  { re: /발간사/,           id: '기획-발간사', org: '전남광주통합특별시교육청교육연구정보원', author: '김옥란' },
  { re: /창간호_?소개|발간취지/, id: '기획-창간호소개', org: '『전남광주교육 동행』 편집진', author: '' }
];
function matchKihoek_(name) {
  if (!/^00_기획_/.test(name)) return null;
  for (var i = 0; i < KIHOEK_FILES.length; i++) if (KIHOEK_FILES[i].re.test(name)) return KIHOEK_FILES[i];
  var rest = name.replace(/^00_기획_/, '').replace(/_?검토\s*의견.*$|\.(hwpx|hwp|pdf)$/gi, '').replace(/_/g, '');
  return { id: '기획-' + rest.slice(0, 12), org: '', author: '' };
}

function processFile_(ss, file, info) {
  var analysis = null, error = '';
  if (info.ext === 'hwpx') {
    try { analysis = analyzeHwpx_(file.getBlob()); }
    catch (e) { error = '분석 실패: ' + String(e.message || e).slice(0, 80); }
  }
  updateMainRow_(ss, file, info, analysis, error);
  var tableNote = '';
  if (analysis) tableNote = replaceMemos_(ss, info, analysis);
  refreshCounts_(ss, info.id, info.ext, analysis);
  var msg = error ? error : (!analysis ? info.ext.toUpperCase() + ' 연결' : '완료' + tableNote);
  return { msg: msg, memos: analysis ? analysis.memos.length : '', red: analysis ? analysis.colored.length : '' };
}

/** HWPX 압축을 풀어 메모·빨간 글씨·사진 수·제목을 뽑습니다. */
function analyzeHwpx_(blob) {
  blob.setContentType('application/zip');
  var parts = Utilities.unzip(blob);
  var sections = [], header = '', preview = '', images = 0;
  parts.forEach(function (p) {
    var n = p.getName();
    if (/^Contents\/section\d+\.xml$/.test(n)) sections.push({ n: n, xml: p.getDataAsString('UTF-8') });
    else if (n === 'Contents/header.xml') header = p.getDataAsString('UTF-8');
    else if (n === 'Preview/PrvText.txt') preview = p.getDataAsString('UTF-8');
    else if (/^BinData\/.*\.(jpe?g|png|bmp|gif|tiff?|wmf|emf)$/i.test(n)) images++;
  });
  sections.sort(function (a, b) { return a.n < b.n ? -1 : 1; });
  var res = parseHwpxXml_(sections.map(function (s) { return s.xml; }), header);
  res.images = images;
  res.title = firstTitleLine_(preview);
  return res;
}

/** section XML 목록과 header XML에서 메모와 빨간 글씨를 뽑습니다. (XmlService 사용) */
function parseHwpxXml_(sectionXmls, headerXml) {
  var red = {};
  if (headerXml) {
    walk_(XmlService.parse(headerXml).getRootElement(), function (el) {
      if (el.getName() !== 'charPr') return;
      var c = attr_(el, 'textColor').toUpperCase();
      if (RED_COLORS.indexOf(c) >= 0) red[attr_(el, 'id')] = true;
    });
  }
  var memos = [], colored = [], tables = [];
  sectionXmls.forEach(function (xml) {
    var root = XmlService.parse(xml).getRootElement();
    var open = {}; // 메모 id → 본문 위치 글자
    var order = [];
    (function visit(el, runRed, inMemo) {
      var name = el.getName();
      if (name === 'tbl') {
        var opinions = readOpinionTable_(el);
        if (opinions) { tables = tables.concat(opinions); return; } // 의견표 글자는 본문·빨간 글씨로 세지 않음
      }
      if (name === 'fieldBegin' && attr_(el, 'type') === 'MEMO') {
        var id = attr_(el, 'id'), author = '', body = [];
        el.getChildren().forEach(function (c) {
          if (c.getName() === 'parameters') {
            c.getChildren().forEach(function (pp) { if (attr_(pp, 'name') === 'Author') author = pp.getText(); });
          } else if (c.getName() === 'subList') {
            c.getChildren().forEach(function (p) { if (p.getName() === 'p') body.push(textOf_(p)); });
          }
        });
        memos.push({ id: id, author: author, memo: body.join('\n').trim(), anchor: '' });
        open[id] = '';
        order.push(id);
        return; // 메모 본문은 본문 글자에 넣지 않음
      }
      if (name === 'fieldEnd') {
        var bid = attr_(el, 'beginIDRef');
        if (open.hasOwnProperty(bid)) {
          memos.forEach(function (m) { if (m.id === bid) m.anchor = open[bid].slice(0, 80); });
          delete open[bid];
        }
        return;
      }
      if (name === 'run') {
        var isRed = !!red[attr_(el, 'charPrIDRef')];
        var runText = '';
        el.getChildren().forEach(function (c) {
          if (c.getName() === 't') { var tx = c.getValue(); runText += tx; addOpen_(open, tx); }
          else visit(c, isRed, inMemo);
        });
        if (isRed && runText.trim()) colored.push(runText.trim().slice(0, 120));
        return;
      }
      el.getChildren().forEach(function (c) { visit(c, runRed, inMemo); });
    })(root, false, false);
  });
  return { memos: memos, colored: colored, tables: tables };
}

/**
 * 원고 끝에 붙은 편집위원 의견표를 읽습니다.
 *  예) [편집위원회 1차 검토 의견 및 수정 요청] / [정지현 편집위원 1차 검토 의견 및 수정 요청]
 *      [박미옥 편집위원 1차 검토 의견] — 열: 순서 | 구분·위치 | (확인 내용·원문) | 수정·보완 의견
 * 의견표가 아니면 null.
 */
function readOpinionTable_(tbl) {
  var rows = childrenNamed_(tbl, 'tr').map(function (tr) { return childrenNamed_(tr, 'tc').map(cellText_); });
  if (!rows.length) return null;
  var head = rows.slice(0, 3).map(function (r) { return r.join(' '); }).join(' ');
  if (!/검토\s*의견/.test(head)) return null;
  var hIdx = -1;
  for (var i = 0; i < rows.length; i++) {
    if (/^순서/.test(rows[i][0] || '') && rows[i].some(function (c) { return /수정/.test(c); })) { hIdx = i; break; }
  }
  if (hIdx < 0) return null;
  var who = (head.match(/\[\s*([^\]]*?)\s*(?:1차\s*)?검토\s*의견/) || [])[1] || '편집위원회';
  var out = [];
  rows.slice(hIdx + 1).forEach(function (r) {
    if (!/^\d+$/.test(r[0] || '')) return;
    var where = r[1] || '', fix = r[r.length - 1] || '', orig = r.length >= 4 ? (r[2] || '') : '';
    var text = (where ? where + ': ' : '') + (orig ? orig + ' → ' : '') + fix;
    out.push({ no: Number(r[0]), where: where, text: text.trim(), author: who + ' 1차 검토' });
  });
  return out.length ? out : null;
}

function childrenNamed_(el, name) {
  var out = [];
  (function find(e) {
    e.getChildren().forEach(function (c) {
      if (c.getName() === name) out.push(c);
      else if (c.getName() !== 'tbl') find(c); // 안쪽 표는 건너뜀
    });
  })(el);
  return out;
}

function cellText_(tc) {
  var paras = [];
  (function find(e) {
    e.getChildren().forEach(function (c) {
      if (c.getName() === 'p') paras.push(textOf_(c).trim());
      else find(c);
    });
  })(tc);
  return paras.filter(String).join(' ').replace(/\s+/g, ' ').trim();
}

function addOpen_(open, tx) { for (var k in open) open[k] += tx; }
function attr_(el, name) { var a = el.getAttribute(name); return a ? a.getValue() : ''; }
function textOf_(el) {
  var s = '';
  walk_(el, function (e) { if (e.getName() === 't') s += e.getValue(); });
  return s;
}
function walk_(el, fn) { fn(el); el.getChildren().forEach(function (c) { walk_(c, fn); }); }

function firstTitleLine_(prv) {
  var lines = String(prv || '').split(/[\r\n]+/).map(function (l) { return l.trim(); }).filter(String);
  for (var i = 0; i < lines.length; i++) {
    if (/^(\[.*\]|부제:?)/.test(lines[i]) && lines[i].length < 40) continue;
    return lines[i].replace(/^[<\s]+|[>\s]+$/g, '').slice(0, 80);
  }
  return '';
}

// ---------- 시트 쓰기 ----------

var COL = { id: 1, type: 2, section: 3, org: 4, author: 5, title: 6, file1: 7, link1: 8, file2: 9, link2: 10,
            form: 11, memo: 12, img: 13, status: 14, submitted: 15, date: 16, note: 17 };

function updateMainRow_(ss, file, info, analysis, error) {
  var sh = ss.getSheetByName(SHEET_MAIN);
  var vals = sh.getDataRange().getValues();
  var rowIdx = -1;
  for (var i = 1; i < vals.length; i++) if (String(vals[i][0]) === info.id) { rowIdx = i + 1; break; }
  var link = 'https://drive.google.com/file/d/' + file.getId() + '/view';

  if (rowIdx < 0) { // 새 원고 → 맨 아래에 추가
    var g = guessFromName_(info);
    var row = [info.id, info.type, g.section, g.org, g.author, (analysis && analysis.title) || '', '', '', '', '',
               '', '', '', '검토본 있음', false, '', '자동 추가(' + today_() + '). 집필자·소속 확인 필요'];
    sh.appendRow(row);
    rowIdx = sh.getLastRow();
    sh.getRange(rowIdx, COL.submitted).insertCheckboxes();
    vals.push(row);
  }
  var cur = sh.getRange(rowIdx, 1, 1, 17).getValues()[0];
  if (info.slot === 2) {
    sh.getRange(rowIdx, COL.file2, 1, 2).setValues([[info.name, link]]);
  } else {
    sh.getRange(rowIdx, COL.file1, 1, 2).setValues([[info.name, link]]);
  }
  if (cur[COL.status - 1] !== '검토본 있음') sh.getRange(rowIdx, COL.status).setValue('검토본 있음');
  if (!cur[COL.title - 1] && analysis && analysis.title) sh.getRange(rowIdx, COL.title).setValue(analysis.title);
  var note = String(cur[COL.note - 1] || '');
  var newNote = note.replace(/\.?\s*10MB 초과로 내용 미분석/, '').replace(/^\.\s*/, '');
  if (error) newNote = (newNote ? newNote + '. ' : '') + error;
  if (newNote !== note) sh.getRange(rowIdx, COL.note).setValue(newNote);
}

function guessFromName_(info) {
  if (info.kihoek) return { section: '기획', org: info.kihoek.org || '', author: info.kihoek.author || '' };
  var base = info.name.replace(/\.(hwpx|hwp|pdf)$/i, '').replace(/\(수정[^)]*\)|_?검토본\s*\d/g, '');
  if (info.type === '지원청') {
    var reg = (base.split('_')[1] || '').replace(/\s*원고.*$/, '').trim();
    return { section: '교육지원청 이야기', org: reg ? reg + '교육지원청' : '', author: '' };
  }
  var parts = base.split('_');
  var last = parts[parts.length - 1] || '';
  var m = last.match(/^(.+?)\((.+)\)$/);
  var author = m ? m[1] : last;
  var org = m ? m[2] : (parts.length > 3 ? parts[parts.length - 2] : '');
  return { section: parts[1] || '', org: org, author: author.trim() };
}

function replaceMemos_(ss, info, a) {
  var sh = ss.getSheetByName(SHEET_MEMO);
  var vals = sh.getDataRange().getValues();
  var head = vals.shift();
  var tag = info.slot === 2 ? '(검토본2)' : '';
  var hasManual = false;
  var keep = vals.filter(function (r) {
    if (String(r[0]) !== info.id) return !!r[0];
    if (String(r[1]) === MANUAL_KIND) { hasManual = true; return true; } // 직접 입력한 '편집위원 의견'은 자동 동기화가 지우지 않음
    var isSlot2 = String(r[1]).indexOf('검토본2') >= 0;
    return info.slot === 2 ? !isSlot2 : isSlot2;
  });
  var add = [];
  a.memos.forEach(function (m, i) { add.push([info.id, '메모' + tag, i + 1, m.anchor, m.memo, m.author]); });
  a.colored.forEach(function (c, i) { add.push([info.id, '빨간 글씨' + tag, i + 1, c, RED_NOTE, '']); });
  // 원고 끝 의견표 → '편집위원 의견표' (허브에서 노란 상자로 보임). 같은 내용을 직접 입력해 둔 원고는 겹치지 않게 넣지 않음
  var tables = a.tables || [], note = '';
  if (tables.length && hasManual) note = ' (의견표 ' + tables.length + '건: 직접 입력 의견이 있어 생략)';
  else if (tables.length) {
    tables.forEach(function (t, i) { add.push([info.id, TABLE_KIND + tag, i + 1, t.where, t.text, t.author]); });
    note = ' (의견표 ' + tables.length + '건)';
  }
  var rows = [head].concat(keep, add);
  sh.clearContents();
  sh.getRange(1, 1, rows.length, head.length).setNumberFormat('@').setValues(rows.map(function (r) {
    return r.map(function (v) { return v === null || v === undefined ? '' : String(v); });
  }));
  return note;
}

function refreshCounts_(ss, id, ext, analysis) {
  var memoVals = ss.getSheetByName(SHEET_MEMO).getDataRange().getValues();
  var m = 0, r = 0, t = 0;
  memoVals.forEach(function (row) {
    if (String(row[0]) !== id) return;
    var k = String(row[1]);
    if (k.indexOf('메모') === 0) m++;
    else if (k.indexOf('빨간') === 0) r++;
    else if (k.indexOf('편집위원') === 0) t++; // 의견표 + 직접 입력 의견
  });
  var sh = ss.getSheetByName(SHEET_MAIN);
  var ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) !== id) continue;
    var row = i + 2;
    var parts = [];
    if (m) parts.push('메모');
    if (r) parts.push('빨간 글씨');
    if (t) parts.push('의견표');
    var form = parts.length ? parts.join('+') : '의견 없음';
    if (!analysis && ext === 'pdf') form = 'PDF(의견 없음)';
    if (!analysis && ext === 'hwp') form = '미분석(HWP)';
    if (!analysis && ext === 'hwpx') form = '미분석';
    sh.getRange(row, COL.form).setValue(form);
    sh.getRange(row, COL.memo).setValue(m + t); // 메모 + 편집위원 의견(표·직접 입력) 수
    if (analysis) sh.getRange(row, COL.img).setValue(analysis.images);
    break;
  }
}

function getSyncSheet_(ss) {
  var sh = ss.getSheetByName(SHEET_SYNC);
  if (!sh) {
    sh = ss.insertSheet(SHEET_SYNC);
    sh.appendRow(['파일 ID', '파일명', '원고번호', '칸', '파일 수정시각', '처리시각', '메모 수', '빨간 글씨 수', '결과']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function writeSyncLog_(sh, file, info, updated, res) {
  var vals = sh.getDataRange().getValues();
  // 수정시각은 글자로 저장(앞에 ')해야 날짜로 바뀌지 않고 다음 비교가 맞습니다.
  var row = [file.getId(), info.name, info.id, info.slot === 2 ? '검토본2' : '검토본', "'" + updated,
             Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'), res.memos, res.red, res.msg];
  for (var i = 1; i < vals.length; i++) {
    if (vals[i][0] === file.getId()) { sh.getRange(i + 1, 1, 1, row.length).setValues([row]); return; }
  }
  sh.appendRow(row);
}

function today_() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd'); }
