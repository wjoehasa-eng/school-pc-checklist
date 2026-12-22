/**
 * 교실 PC 세팅 — 구글 시트 백엔드 (v1.0.0)
 * ─────────────────────────────────────────────────────────
 * [설치 순서]
 *  1) 시트에서 [확장 프로그램 → Apps Script] 로 열고, 편집기 왼쪽 위 프로젝트 이름을 먼저 "교실 PC 세팅" 으로 바꿉니다.
 *     · script.new 에서 새 프로젝트로 열었다면: 왼쪽 [프로젝트 설정] → 스크립트 속성에
 *       이름 SPREADSHEET_ID, 값 <시트 주소의 /d/ 와 /edit 사이 값> 을 저장하세요.
 *       (시트 주소를 이 코드에 직접 적지 마세요 — 코드는 공개 저장소에도 들어갑니다.)
 *  2) 이 파일 전체를 붙여넣고 저장합니다.
 *  3) [배포 → 새 배포 → 유형 "웹 앱"]
 *       · 다음 사용자로 실행: 나(본인)
 *       · 액세스 권한: 모든 사용자
 *     → 나오는 웹 앱 주소(…/exec)를 앱 설정(⚙)에 붙여넣거나,
 *       앱 주소 뒤에 #s=<주소> 를 붙여 엽니다.
 *
 * [시트 구성] (시트가 비어 있으면 첫 요청 때 머리글을 만듭니다)
 *  items  : id | tab | title | tag | guide | cmd | link | sort | createdAt | updatedAt
 *           tab 값은 new(신학기 세팅) / end(학년말 정리) / tools(도구 챙기기)
 *  checks : year | itemId | checkedAt      (연도별 체크 표시 — 항목·가이드는 해가 바뀌어도 유지)
 *
 * [엔드포인트]
 *  GET  /exec                → { ok, app, version, items, checks, years, updatedAt }
 *  GET  /exec?action=ping    → { ok, app, version, time }
 *  POST /exec  (본문: text/plain JSON — CORS preflight 없이 전송)
 *    { action:'toggleCheck', year, itemId, checked }
 *    { action:'upsertItem',  item:{id?, tab, title, tag, guide, cmd, link, sort?} }
 *    { action:'deleteItem',  id }
 *    { action:'saveAll',     items:[...], checks:[...] (선택 — 함께 보내면 체크도 통째로 교체) }
 *    { action:'resetYear',   year }
 *
 * [규칙]
 * - 쓰기 작업은 LockService 로 한 번에 하나씩 처리합니다.
 * - 웹 앱 주소(/exec)는 열쇠와 같습니다. 공개 저장소·SNS·채팅방에 올리지 마세요.
 * - 시트 공유는 하지 않습니다. 시트 소유자(나)만 열 수 있는 비공개 상태로 둡니다.
 */

var APP = 'school-pc-checklist';
var VERSION = '1.0.0';
var TZ = 'Asia/Seoul';
var SPREADSHEET_ID = ''; // 이 시트에 붙은 스크립트면 비워 둡니다. (또는 스크립트 속성 SPREADSHEET_ID)

var ITEMS_SHEET = 'items';
var CHECKS_SHEET = 'checks';
var ITEM_HEADERS = ['id', 'tab', 'title', 'tag', 'guide', 'cmd', 'link', 'sort', 'createdAt', 'updatedAt'];
var CHECK_HEADERS = ['year', 'itemId', 'checkedAt'];
var VALID_TABS = ['new', 'end', 'tools'];

/* ───────────────────────── 기본 도우미 ───────────────────────── */

function ss_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  var id = String(SPREADSHEET_ID || '').trim();
  if (!id) {
    try { id = String(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') || '').trim(); } catch (e) {}
  }
  if (!id) {
    throw new Error('시트를 찾지 못했습니다. 이 시트의 [확장 프로그램 → Apps Script]로 열거나, 스크립트 속성 SPREADSHEET_ID를 설정하세요.');
  }
  return SpreadsheetApp.openById(id);
}

function sheet_(name, headers) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function now_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

function touch_() {
  var iso = new Date().toISOString();
  try { PropertiesService.getDocumentProperties().setProperty('updatedAt', iso); } catch (e) {}
  return iso;
}

function updatedAt_() {
  try { return String(PropertiesService.getDocumentProperties().getProperty('updatedAt') || ''); } catch (e) { return ''; }
}

function tabOf_(v) {
  var s = String(v == null ? '' : v).trim();
  return VALID_TABS.indexOf(s) >= 0 ? s : 'new';
}

/* ───────────────────────── 읽기 ───────────────────────── */

function readItems_() {
  var sh = sheet_(ITEMS_SHEET, ITEM_HEADERS);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(2, 1, last - 1, ITEM_HEADERS.length).getValues();
  var items = [];
  for (var i = 0; i < values.length; i++) {
    var r = values[i];
    var id = String(r[0] || '').trim();
    var title = String(r[2] || '').trim();
    if (!id || !title) continue;
    items.push({
      id: id,
      tab: tabOf_(r[1]),
      title: title,
      tag: String(r[3] || '').trim(),
      guide: String(r[4] || ''),
      cmd: String(r[5] || ''),
      link: String(r[6] || '').trim(),
      sort: Number(r[7]) || (i + 1),
      createdAt: String(r[8] || ''),
      updatedAt: String(r[9] || '')
    });
  }
  return items;
}

function readChecks_() {
  var sh = sheet_(CHECKS_SHEET, CHECK_HEADERS);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(2, 1, last - 1, CHECK_HEADERS.length).getValues();
  var checks = [];
  for (var i = 0; i < values.length; i++) {
    var year = String(values[i][0] || '').trim();
    var itemId = String(values[i][1] || '').trim();
    if (!year || !itemId) continue;
    checks.push({ year: year, itemId: itemId, checkedAt: String(values[i][2] || '') });
  }
  return checks;
}

/* ───────────────────────── 쓰기 ───────────────────────── */

function writeItems_(items) {
  var sh = sheet_(ITEMS_SHEET, ITEM_HEADERS);
  var old = sh.getLastRow();
  if (old > 1) sh.getRange(2, 1, old - 1, ITEM_HEADERS.length).clearContent();
  if (!items || !items.length) return 0;
  var stamp = now_();
  var rows = [];
  for (var i = 0; i < items.length; i++) {
    var it = items[i];
    rows.push([
      String(it.id || '').trim(),
      tabOf_(it.tab),
      String(it.title || '').trim(),
      String(it.tag || '').trim(),
      String(it.guide || ''),
      String(it.cmd || ''),
      String(it.link || '').trim(),
      Number(it.sort) || (i + 1),
      String(it.createdAt || '') || stamp,
      String(it.updatedAt || '') || stamp
    ]);
  }
  sh.getRange(2, 1, rows.length, ITEM_HEADERS.length).setValues(rows);
  return rows.length;
}

function writeChecks_(rows) {
  var sh = sheet_(CHECKS_SHEET, CHECK_HEADERS);
  var old = sh.getLastRow();
  if (old > 1) sh.getRange(2, 1, old - 1, CHECK_HEADERS.length).clearContent();
  if (!rows || !rows.length) return 0;
  sh.getRange(2, 1, rows.length, CHECK_HEADERS.length).setValues(rows);
  return rows.length;
}

function normalizeCheckRows_(raw) {
  var out = [];
  var seen = {};
  var stamp = now_();
  function push(year, itemId, at) {
    var y = String(year == null ? '' : year).trim();
    var id = String(itemId == null ? '' : itemId).trim();
    if (!y || !id) return;
    var k = y + '|' + id;
    if (seen[k]) return;
    seen[k] = true;
    out.push([y, id, String(at || '') || stamp]);
  }
  if (Array.isArray(raw)) {
    for (var i = 0; i < raw.length; i++) {
      var c = raw[i] || {};
      push(c.year, c.itemId, c.checkedAt);
    }
  } else if (raw && typeof raw === 'object') {
    Object.keys(raw).forEach(function (y) {
      var v = raw[y];
      if (Array.isArray(v)) { v.forEach(function (id) { push(y, id, ''); }); return; }
      if (v && typeof v === 'object') { Object.keys(v).forEach(function (id) { push(y, id, v[id]); }); }
    });
  }
  return out;
}

/* ───────────────────────── 액션 ───────────────────────── */

function toggleCheck_(body) {
  var year = String(body.year || '').trim();
  var itemId = String(body.itemId || '').trim();
  var checked = !!body.checked;
  if (!year || !itemId) return { ok: false, error: 'year 와 itemId 가 필요합니다.' };
  var sh = sheet_(CHECKS_SHEET, CHECK_HEADERS);
  var last = sh.getLastRow();
  var hits = [];
  if (last >= 2) {
    var rows = sh.getRange(2, 1, last - 1, 2).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === year && String(rows[i][1]).trim() === itemId) hits.push(i + 2);
    }
  }
  if (checked) {
    if (!hits.length) {
      sh.appendRow([year, itemId, now_()]);
    } else {
      for (var k = hits.length - 1; k >= 1; k--) sh.deleteRow(hits[k]);
      sh.getRange(hits[0], 3).setValue(now_());
    }
  } else {
    for (var m = hits.length - 1; m >= 0; m--) sh.deleteRow(hits[m]);
  }
  return { ok: true, year: year, itemId: itemId, checked: checked };
}

function upsertItem_(body) {
  var it = body.item || {};
  var id = String(it.id || '').trim();
  var title = String(it.title || '').trim();
  if (!title) return { ok: false, error: '제목(title)이 비어 있습니다.' };
  if (!id) id = 'i_' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);

  var sh = sheet_(ITEMS_SHEET, ITEM_HEADERS);
  var last = sh.getLastRow();
  var rowIndex = -1;
  var createdAt = '';
  var tabMax = { new: 0, end: 0, tools: 0 };
  if (last >= 2) {
    var rows = sh.getRange(2, 1, last - 1, ITEM_HEADERS.length).getValues();
    for (var i = 0; i < rows.length; i++) {
      var rid = String(rows[i][0] || '').trim();
      if (rid === id) {
        rowIndex = i + 2;
        createdAt = String(rows[i][8] || '');
      } else if (rid) {
        var t = tabOf_(rows[i][1]);
        var s = Number(rows[i][7]) || 0;
        if (s > tabMax[t]) tabMax[t] = s;
      }
    }
  }
  var tab = tabOf_(it.tab);
  var sortVal = rowIndex < 0 ? (tabMax[tab] + 1) : (Number(it.sort) || (tabMax[tab] + 1));
  var stamp = now_();
  var row = [
    id, tab, title,
    String(it.tag || '').trim(),
    String(it.guide || ''),
    String(it.cmd || ''),
    String(it.link || '').trim(),
    sortVal,
    createdAt || stamp,
    stamp
  ];
  if (rowIndex >= 0) sh.getRange(rowIndex, 1, 1, ITEM_HEADERS.length).setValues([row]);
  else sh.appendRow(row);

  return {
    ok: true,
    item: { id: row[0], tab: row[1], title: row[2], tag: row[3], guide: row[4], cmd: row[5], link: row[6], sort: row[7], createdAt: row[8], updatedAt: row[9] }
  };
}

function deleteItem_(body) {
  var id = String(body.id || '').trim();
  if (!id) return { ok: false, error: 'id 가 필요합니다.' };
  var removed = 0;

  var sh = sheet_(ITEMS_SHEET, ITEM_HEADERS);
  var last = sh.getLastRow();
  if (last >= 2) {
    var vals = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0] || '').trim() === id) { sh.deleteRow(i + 2); removed++; }
    }
  }

  var cs = sheet_(CHECKS_SHEET, CHECK_HEADERS);
  var clast = cs.getLastRow();
  if (clast >= 2) {
    var cv = cs.getRange(2, 2, clast - 1, 1).getValues();
    for (var j = cv.length - 1; j >= 0; j--) {
      if (String(cv[j][0] || '').trim() === id) cs.deleteRow(j + 2);
    }
  }
  return { ok: true, id: id, removed: removed };
}

function saveAll_(body) {
  var items = Array.isArray(body.items) ? body.items : null;
  if (!items) return { ok: false, error: 'items 배열이 필요합니다.' };
  var clean = [];
  var seen = {};
  for (var i = 0; i < items.length; i++) {
    var it = items[i] || {};
    var title = String(it.title || '').trim();
    if (!title) continue;
    var id = String(it.id || '').trim() || ('i_' + Date.now().toString(36) + i);
    if (seen[id]) continue;
    seen[id] = true;
    clean.push({
      id: id, tab: it.tab, title: title, tag: it.tag, guide: it.guide, cmd: it.cmd, link: it.link,
      sort: it.sort, createdAt: it.createdAt, updatedAt: it.updatedAt
    });
  }
  var out = { ok: true, items: writeItems_(clean) };
  if (body.checks !== undefined) {
    out.checks = writeChecks_(normalizeCheckRows_(body.checks));
  }
  return out;
}

function resetYear_(body) {
  var year = String(body.year || '').trim();
  if (!year) return { ok: false, error: 'year 가 필요합니다.' };
  var sh = sheet_(CHECKS_SHEET, CHECK_HEADERS);
  var last = sh.getLastRow();
  var deleted = 0;
  if (last >= 2) {
    var vals = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0] || '').trim() === year) { sh.deleteRow(i + 2); deleted++; }
    }
  }
  return { ok: true, year: year, deleted: deleted };
}

/* ───────────────────────── 진입점 ───────────────────────── */

function doGet(e) {
  try {
    var action = String((e && e.parameter && e.parameter.action) || '');
    if (action === 'ping') {
      return json_({ ok: true, app: APP, version: VERSION, time: now_() });
    }
    var items = readItems_();
    var checks = readChecks_();
    var yearSet = {};
    for (var i = 0; i < checks.length; i++) yearSet[checks[i].year] = true;
    return json_({
      ok: true,
      app: APP,
      version: VERSION,
      items: items,
      checks: checks,
      years: Object.keys(yearSet).sort(),
      updatedAt: updatedAt_() || now_()
    });
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var locked = false;
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var action = String(body.action || '');
    lock.waitLock(20000);
    locked = true;

    var result;
    if (action === 'toggleCheck') result = toggleCheck_(body);
    else if (action === 'upsertItem') result = upsertItem_(body);
    else if (action === 'deleteItem') result = deleteItem_(body);
    else if (action === 'saveAll') result = saveAll_(body);
    else if (action === 'resetYear') result = resetYear_(body);
    else result = { ok: false, error: '알 수 없는 action 입니다: ' + action };

    if (result && result.ok) {
      result.app = APP;
      result.version = VERSION;
      result.updatedAt = touch_();
    }
    return json_(result);
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  } finally {
    if (locked) { try { lock.releaseLock(); } catch (e2) {} }
  }
}
