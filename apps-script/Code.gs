/**
 * 히브리어 변화형 10분 — 구글 시트 저장용 Apps Script
 *
 * 앱이 이 웹 앱을 통해 학습 기록을 시트에 쓰고, 다른 기기에서 다시 읽어 갑니다.
 * 동기화 코드는 앱에서 처음 연결할 때 넣은 값으로 정해집니다(6자 이상). 이 파일에는 코드를 적지 않습니다.
 * 코드를 바꾸려면 시트 메뉴 '히브리어 10분 → 동기화 코드 초기화'를 누른 뒤 앱에서 새 코드로 다시 연결합니다.
 * 이 파일을 고친 뒤에는 '배포 → 배포 관리 → ✏️ → 버전: 새 버전 → 배포'를 해야 반영됩니다.
 */
const VERSION = 1;
const SHEET_LOG = '학습일지';        // 사람이 보는 시트: 마친 과
const SHEET_STATS = '유형별 정답률';  // 사람이 보는 시트: 유형별 정답률
const SHEET_CARDS = '카드기록';      // 카드별 복습 기록 (앱이 읽고 씀)
const SHEET_SYNC = '동기화';         // 앱이 읽고 쓰는 나머지 값. 손으로 고치지 마세요.
const LOG_HEAD = ['과', '제목', '마친 날'];
const STATS_HEAD = ['유형', '푼 문제', '정답', '정답률'];
const CARDS_HEAD = ['카드', '상자', '복습일 번호', '푼 횟수', '틀린 횟수', '다음 복습일'];
const SYNC_HEAD = ['항목', '값'];
const MAX_FAILS = 8;                 // 코드를 이만큼 틀리면 10분 동안 잠깁니다.

function doGet() {
  return out({ ok: true, app: 'hebrew10', version: VERSION });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const raw = (e && e.postData && e.postData.contents) || '';
    if (raw.length > 600000) return out({ ok: false, error: 'size' });
    const d = JSON.parse(raw);
    const gate = checkCode(d.code);
    if (gate) return out({ ok: false, error: gate });
    lock.waitLock(20000);
    if (d.op === 'get') return out({ ok: true, version: VERSION, data: readState() });
    if (d.op === 'put') {
      const p = cleanState(d.data);
      if (!p) return out({ ok: false, error: 'data' });
      writeState(p, d.view || {});
      return out({ ok: true, version: VERSION, cards: Object.keys(p.cards).length });
    }
    return out({ ok: false, error: 'op' });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ───────── 동기화 코드 ───────── */
function checkCode(code) {
  code = String(code || '');
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= MAX_FAILS) return 'locked';
  if (code.length < 6 || code.length > 64) return 'code';
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('CODE_HASH');
  const h = hash(code);
  if (!saved) { props.setProperty('CODE_HASH', h); return ''; }   // 처음 연결한 코드가 이 시트의 코드가 됩니다.
  if (saved === h) return '';
  cache.put('fails', String(fails + 1), 600);
  return 'code';
}
function hash(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}
function onOpen() {
  SpreadsheetApp.getUi().createMenu('히브리어 10분').addItem('동기화 코드 초기화', 'resetCode').addToUi();
}
function resetCode() {
  PropertiesService.getScriptProperties().deleteProperty('CODE_HASH');
  CacheService.getScriptCache().remove('fails');
  SpreadsheetApp.getUi().alert('동기화 코드를 지웠습니다. 앱의 저장 탭에서 새 코드로 다시 연결하면 그 코드가 새 동기화 코드가 됩니다.');
}

/* ───────── 읽기 ───────── */
function readState() {
  const meta = {};
  body(sheet(SHEET_SYNC, SYNC_HEAD)).forEach(function (r) { meta[String(r[0])] = r[1]; });
  if (!Number(meta.updated)) return null;
  const j = function (k, d) { try { const v = JSON.parse(String(meta[k] || '')); return v == null ? d : v; } catch (x) { return d; } };
  const cards = {};
  body(sheet(SHEET_CARDS, CARDS_HEAD)).forEach(function (r) {
    if (r[0] !== '') cards[String(r[0])] = [Number(r[1]) || 0, Number(r[2]) || 0, Number(r[3]) || 0, Number(r[4]) || 0];
  });
  return { v: 1, updated: Number(meta.updated), done: j('done', {}), days: j('days', []), stats: j('stats', {}), writes: j('writes', {}), cards: cards };
}

/* ───────── 쓰기 ───────── */
function writeState(p, view) {
  const day = function (n) { return Utilities.formatDate(new Date(n * 86400000), 'UTC', 'yyyy-MM-dd'); };
  const cards = Object.keys(p.cards).sort().map(function (k) { const c = p.cards[k]; return [k, c[0], c[1], c[2], c[3], day(c[1])]; });
  replaceBody(sheet(SHEET_CARDS, CARDS_HEAD), CARDS_HEAD.length, cards);
  replaceBody(sheet(SHEET_SYNC, SYNC_HEAD), SYNC_HEAD.length, [
    ['updated', String(p.updated)], ['done', JSON.stringify(p.done)], ['days', JSON.stringify(p.days)],
    ['stats', JSON.stringify(p.stats)], ['writes', JSON.stringify(p.writes)]
  ]);
  replaceBody(sheet(SHEET_LOG, LOG_HEAD), LOG_HEAD.length, table(view.log, LOG_HEAD.length, 60));
  replaceBody(sheet(SHEET_STATS, STATS_HEAD), STATS_HEAD.length, table(view.stats, STATS_HEAD.length, 30));
}
// 앱에서 온 기록은 모양을 확인한 것만 받습니다.
function cleanState(j) {
  if (!j || typeof j !== 'object' || j.v !== 1) return null;
  const keyOk = function (k) { return /^[A-Za-z0-9][\w-]{0,59}$/.test(k); };
  const nums = function (a, n) { return Array.isArray(a) && a.length === n && a.every(function (x) { return typeof x === 'number' && isFinite(x); }); };
  const p = { v: 1, updated: Number(j.updated) || Date.now(), done: {}, days: [], stats: {}, writes: {}, cards: {} };
  Object.keys(j.done || {}).forEach(function (k) { if (keyOk(k) && typeof j.done[k] === 'number') p.done[k] = j.done[k]; });
  if (Array.isArray(j.days)) p.days = j.days.filter(function (x) { return typeof x === 'number'; }).slice(-120);
  Object.keys(j.cards || {}).slice(0, 5000).forEach(function (k) { if (keyOk(k) && nums(j.cards[k], 4)) p.cards[k] = j.cards[k]; });
  ['stats', 'writes'].forEach(function (f) { Object.keys(j[f] || {}).slice(0, 200).forEach(function (k) { if (keyOk(k) && nums(j[f][k], 2)) p[f][k] = j[f][k]; }); });
  return p;
}
function table(list, width, max) {
  if (!Array.isArray(list)) return [];
  return list.slice(0, max).filter(function (r) { return Array.isArray(r) && r.length === width; }).map(function (r) { return r.map(cell); });
}
// 수식으로 읽히지 않도록, =, +, -, @ 로 시작하는 글자는 앞에 작은따옴표를 붙입니다.
function cell(v) {
  if (typeof v === 'number' && isFinite(v)) return v;
  const s = String(v == null ? '' : v).slice(0, 200);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

/* ───────── 시트 도우미 ───────── */
function sheet(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');   // 날짜·숫자로 멋대로 바뀌지 않게 글자로 둡니다.
  }
  return sh;
}
function body(sh) {
  const last = sh.getLastRow();
  return last < 2 ? [] : sh.getRange(2, 1, last - 1, Math.max(2, sh.getLastColumn())).getValues();
}
function replaceBody(sh, width, list) {
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, Math.max(width, sh.getLastColumn())).clearContent();
  if (list.length) sh.getRange(2, 1, list.length, width).setValues(list);
}
function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
