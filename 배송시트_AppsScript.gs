/**
 * 배송 처리용 Google Apps Script (주문서 출력 관리 프로그램 '배송' 탭 전용)
 *
 * 1) 새 구글 스프레드시트에 탭 2개를 만듭니다: '롯데택배', '바코드스캔'
 *    (탭 순서는 상관없습니다 — 이 코드는 탭 '이름'으로만 찾습니다)
 * 2) 확장 프로그램 > Apps Script 에 이 코드를 전부 붙여넣고 저장
 * 3) 배포 > 새 배포 > 유형 '웹 앱' / 실행: 나 / 액세스 권한: 모든 사용자 > 배포
 * 4) 나온 웹 앱 주소(https://script.google.com/macros/s/.../exec)를
 *    프로그램 관리 탭 '배송 시트 주소' 칸에 넣고 저장 (두 PC 모두)
 * - 코드를 고친 뒤에는 배포 관리 > 연필 > 버전 '새 버전' 으로 다시 배포해야 반영됩니다.
 *
 * 롯데택배 탭: 롯데택배에서 받은 엑셀을 머리줄째 그대로 아래로 계속 붙여넣기
 *   (운송장번호, 상품명(=카페24 주문번호), 수하인명, 집하일자 칸을 머리줄 이름으로 찾음)
 * 바코드스캔 탭: A칸 = 날짜 줄과 스캔한 송장번호, B칸 = 프로그램이 적는 처리 결과
 * 출력기록 탭: 주문서를 출력한 PC가 주문번호·출력 시각·PC를 적음 (자동으로 만들어짐, 손대지 않아도 됨)
 *   (E~H칸 VLOOKUP 등은 자유롭게 써도 됩니다)
 */

const LOTTE_SHEET = '롯데택배';
const SCAN_SHEET = '바코드스캔';
const PRINT_SHEET = '출력기록';   // 프로그램이 출력한 주문을 적는 탭 (없으면 자동으로 만듦)
const SCRIPT_VERSION = 3;

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error("'" + name + "' 탭이 없습니다. 탭 이름을 확인해 주세요.");
  return sh;
}

function ymd_(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyyMMdd');
  }
  return String(v || '').replace(/[^0-9]/g, '').slice(0, 8);
}

/** 최근 days일 집하분: [{w: 운송장, o: 상품명칸(주문번호), n: 수하인명, a: 수하인기본주소, d: 집하일자}] */
function listLotte_(days) {
  const sh = sheet_(LOTTE_SHEET);
  const last = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (last < 1) return { items: [], header: false };
  const vals = sh.getRange(1, 1, last, lastCol).getDisplayValues();
  let iw = -1, io = -1, in_ = -1, id = -1, ir = -1, ia = -1;
  const out = [];
  const limit = Number(days) > 0 ? Number(days) : 5;
  const since = new Date(); since.setDate(since.getDate() - limit);
  const sinceYmd = Utilities.formatDate(since, Session.getScriptTimeZone(), 'yyyyMMdd');
  for (let r = 0; r < vals.length; r++) {
    const row = vals[r];
    const wIdx = row.indexOf('운송장번호');
    if (wIdx >= 0) {                       // 머리줄 (붙여넣을 때마다 다시 나와도 됨)
      iw = wIdx; io = row.indexOf('상품명'); in_ = row.indexOf('수하인명');
      id = row.indexOf('집하일자'); ir = row.indexOf('자료등록일'); ia = row.indexOf('수하인기본주소');
      continue;
    }
    if (iw < 0) continue;
    const w = String(row[iw] || '').replace(/[^0-9]/g, '');
    if (!w) continue;
    let d = id >= 0 ? ymd_(row[id]) : '';
    if (!d && ir >= 0) d = ymd_(row[ir]);
    if (d && d < sinceYmd) continue;
    out.push({ w: w, o: io >= 0 ? String(row[io] || '') : '', n: in_ >= 0 ? String(row[in_] || '') : '',
               a: ia >= 0 ? String(row[ia] || '') : '', d: d });
  }
  return { items: out, header: iw >= 0 };
}

/** B칸이 비었거나 '엑셀 만듦'인 스캔 줄: [{r: 줄번호, v: A칸 값, b: B칸}] (날짜 줄도 함께 — 프로그램이 거름) */
function listScans_() {
  const sh = sheet_(SCAN_SHEET);
  const last = sh.getLastRow();
  if (last < 1) return { items: [] };
  const vals = sh.getRange(1, 1, last, 2).getDisplayValues();
  const out = [];
  for (let r = 0; r < vals.length; r++) {
    const a = String(vals[r][0] || '').trim();
    const b = String(vals[r][1] || '').trim();
    if (!a) continue;
    if (b && b.indexOf('엑셀 만듦') !== 0) continue;   // 처리 끝난 줄은 건너뜀 (엑셀만 만든 줄은 다시 확인)
    out.push({ r: r + 1, v: a, b: b });
  }
  return { items: out };
}

/** rows: "3-7,10,12-13" 형식, text: B칸에 적을 글 */
function markScans_(rows, text) {
  const sh = sheet_(SCAN_SHEET);
  let n = 0;
  String(rows || '').split(',').forEach(function (part) {
    part = part.trim();
    if (!part) return;
    const ab = part.split('-');
    const a = parseInt(ab[0], 10), b = parseInt(ab.length > 1 ? ab[1] : ab[0], 10);
    if (!(a > 0) || !(b >= a)) return;
    const vals = [];
    for (let i = a; i <= b; i++) vals.push([text]);
    sh.getRange(a, 2, b - a + 1, 1).setValues(vals);
    n += b - a + 1;
  });
  return { marked: n };
}

/** 출력 기록 적기: ids "주문1,주문2", t 시각, pc */
function addPrinted_(ids, t, pc) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(PRINT_SHEET);
  if (!sh) {
    sh = ss.insertSheet(PRINT_SHEET);
    sh.appendRow(['주문번호', '출력 시각', 'PC']);
  }
  const rows = String(ids || '').split(',').map(function (x) { return x.trim(); }).filter(String)
    .map(function (id) { return [id, String(t || ''), String(pc || '')]; });
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 3).setValues(rows);
  return { added: rows.length };
}

/** 최근 days일 출력 기록: {주문번호: [시각, PC]} (가장 처음 출력한 때) */
function listPrinted_(days) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PRINT_SHEET);
  if (!sh || sh.getLastRow() < 2) return { items: {} };
  const limit = Number(days) > 0 ? Number(days) : 30;
  const since = new Date(); since.setDate(since.getDate() - limit);
  const sinceTxt = Utilities.formatDate(since, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues();
  const out = {};
  for (let i = 0; i < vals.length; i++) {
    const id = vals[i][0], t = vals[i][1];
    if (!id || t.slice(0, 10) < sinceTxt) continue;
    if (!out[id] || t < out[id][0]) out[id] = [t, vals[i][2]];
  }
  return { items: out };
}

function out_(e, obj) {
  const cb = e && e.parameter && e.parameter.callback;
  const json = JSON.stringify(obj);
  if (cb) return ContentService.createTextOutput(cb + '(' + json + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/** 롯데 엑셀 올리기 (프로그램에서 끌어다 놓기): payload {header:[...], rows:[[...]...]}
 *  이미 탭에 있는 운송장번호는 건너뜀. dry=1이면 세기만 함. 값 형식(숫자/글자)은 엑셀 그대로 */
function appendLotte_(payload, dry) {
  const sh = sheet_(LOTTE_SHEET);
  const header = payload.header || [];
  const rows = payload.rows || [];
  const wi = header.indexOf('운송장번호');
  if (wi < 0) throw new Error("롯데택배 엑셀이 아닙니다 ('운송장번호' 칸이 없음)");
  const have = {};
  const last = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (last > 0 && lastCol > 0) {
    const vals = sh.getRange(1, 1, last, lastCol).getDisplayValues();
    let iw = -1;
    for (let r = 0; r < vals.length; r++) {
      const k = vals[r].indexOf('운송장번호');
      if (k >= 0) { iw = k; continue; }
      if (iw < 0) continue;
      const w = String(vals[r][iw] || '').replace(/[^0-9]/g, '');
      if (w) have[w] = true;
    }
  }
  const add = [];
  let skipped = 0;
  rows.forEach(function (row) {
    const w = String(row[wi] == null ? '' : row[wi]).replace(/[^0-9]/g, '');
    if (!w) return;
    if (have[w]) { skipped++; return; }
    have[w] = true;
    add.push(row);
  });
  if (dry || !add.length) return { added: 0, would: add.length, skipped: skipped };
  const width = header.length;
  const data = [header].concat(add).map(function (r) {
    const x = r.slice(0, width);
    while (x.length < width) x.push('');
    return x;
  });
  if (sh.getMaxColumns() < width) sh.insertColumnsAfter(sh.getMaxColumns(), width - sh.getMaxColumns());
  sh.getRange(sh.getLastRow() + 1, 1, data.length, width).setValues(data);
  return { added: add.length, skipped: skipped };
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  try {
    let res;
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (p.action === 'appendLotte') {
      const lock = LockService.getScriptLock();
      lock.waitLock(30000);
      try { res = appendLotte_(body, p.dry === '1'); } finally { lock.releaseLock(); }
    } else throw new Error('알 수 없는 요청: ' + p.action);
    res.ok = true;
    return out_(e, res);
  } catch (err) {
    return out_(e, { ok: false, error: String(err && err.message || err) });
  }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    let res;
    if (p.action === 'ping') res = { version: SCRIPT_VERSION, lotte: !!SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOTTE_SHEET),
                                     scan: !!SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SCAN_SHEET) };
    else if (p.action === 'listLotte') res = listLotte_(p.days);
    else if (p.action === 'listScans') res = listScans_();
    else if (p.action === 'listPrinted') res = listPrinted_(p.days);
    else if (p.action === 'addPrinted') {
      const lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try { res = addPrinted_(p.ids, p.t, p.pc); } finally { lock.releaseLock(); }
    }
    else if (p.action === 'markScans') {
      const lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try { res = markScans_(p.rows, p.text); } finally { lock.releaseLock(); }
    }
    else throw new Error('알 수 없는 요청: ' + p.action);
    res.ok = true;
    return out_(e, res);
  } catch (err) {
    return out_(e, { ok: false, error: String(err && err.message || err) });
  }
}
