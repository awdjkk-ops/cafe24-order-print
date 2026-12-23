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
 * 5) (한 번만) 매달 자동 정리 켜기: 위쪽 함수 목록에서 setupAutoCleanup 을 고르고 [실행] → 권한 허용
 *    → 매달 1일 새벽 3~4시에 3개월 지난 줄을 지웁니다 (지우기 전에 날짜별 발송 건수는 '일별발송' 탭에 남김)
 *
 * 롯데택배 탭: 롯데택배에서 받은 엑셀을 머리줄째 그대로 아래로 계속 붙여넣기 (프로그램에서 끌어다 놓기도 가능)
 *   (운송장번호, 상품명(=카페24 주문번호), 수하인명, 수하인기본주소, 집하일자 칸만 머리줄 이름으로 찾아 읽음)
 * 바코드스캔 탭: A칸 = 날짜 줄과 스캔한 송장번호 (B칸부터 VLOOKUP 등은 자유롭게)
 *   + 머리줄(1행)에 '처리결과'·'스캔시각' 칸 — 없으면 비어 있는 다음 칸에 자동으로 만듦
 *     처리결과: 프로그램이 적는 처리 결과 / 스캔시각: A칸에 찍는 순간 자동 기록 (발송 건수 날짜 기준)
 *     이 두 칸은 이름만 그대로 두면 위치가 바뀌어도 됩니다
 * 출력기록 탭: 주문서를 출력한 PC가 주문번호·출력 시각·PC를 적음 (자동으로 만들어짐)
 * 일별발송 탭: 정리로 지운 날짜의 발송 건수 (날짜, 건수) — 지우지 않음 (자동으로 만들어짐)
 */

const LOTTE_SHEET = '롯데택배';
const SCAN_SHEET = '바코드스캔';
const PRINT_SHEET = '출력기록';
const DAILY_SHEET = '일별발송';
const KEEP_MONTHS = 3;
const SCRIPT_VERSION = 6;
const RESULT_HEAD = '처리결과';   // 바코드스캔 탭: 프로그램이 처리 결과를 적는 칸 (A~E 스캔·VLOOKUP 칸은 건드리지 않음)
const TIME_HEAD = '스캔시각';     // 바코드스캔 탭: A칸에 찍는 순간 자동으로 적히는 날짜·시각
const NEED = ['운송장번호', '상품명', '수하인명', '수하인기본주소', '집하일자', '자료등록일'];

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error("'" + name + "' 탭이 없습니다. 탭 이름을 확인해 주세요.");
  return sh;
}

function tz_() { return Session.getScriptTimeZone(); }

function ymd_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyyMMdd');
  const s = String(v || '');
  const m = s.match(/(\d{4})\D{0,3}(\d{1,2})\D{0,3}(\d{1,2})/);
  if (m) return m[1] + ('0' + m[2]).slice(-2) + ('0' + m[3]).slice(-2);
  return s.replace(/[^0-9]/g, '').slice(0, 8);
}

function daysAgo_(n) {
  const d = new Date(); d.setDate(d.getDate() - n);
  return Utilities.formatDate(d, tz_(), 'yyyyMMdd');
}

function monthsAgo_(n) {
  const d = new Date(); d.setMonth(d.getMonth() - n);
  return Utilities.formatDate(d, tz_(), 'yyyyMMdd');
}

/** 롯데택배 탭의 머리줄들: [{row, cols:{칸이름: 열번호(1부터)}}] — 붙여넣을 때마다 머리줄이 다시 있어도 됨 */
function lotteHeaders_(sh) {
  const found = sh.createTextFinder('운송장번호').matchEntireCell(true).findAll();
  const lastCol = Math.max(1, sh.getLastColumn());
  const out = [];
  const seen = {};
  found.forEach(function (rg) {
    const r = rg.getRow();
    if (seen[r]) return;
    seen[r] = true;
    const vals = sh.getRange(r, 1, 1, lastCol).getDisplayValues()[0];
    const cols = {};
    NEED.forEach(function (k) { const i = vals.indexOf(k); if (i >= 0) cols[k] = i + 1; });
    out.push({ row: r, cols: cols });
  });
  out.sort(function (a, b) { return a.row - b.row; });
  return out;
}

/** 머리줄 구간별로 필요한 칸만, 아래(최근)부터 읽기. fn(row, 값들{칸이름:값}) 가 false 를 돌려주면 멈춤 */
function scanLotte_(sh, fn, chunk) {
  const heads = lotteHeaders_(sh);
  const last = sh.getLastRow();
  chunk = chunk || 500;
  for (let h = heads.length - 1; h >= 0; h--) {
    const top = heads[h].row + 1;
    const bottom = h + 1 < heads.length ? heads[h + 1].row - 1 : last;
    if (bottom < top) continue;
    const cols = heads[h].cols;
    const keys = Object.keys(cols);
    if (!cols['운송장번호']) continue;
    const c0 = Math.min.apply(null, keys.map(function (k) { return cols[k]; }));
    const c1 = Math.max.apply(null, keys.map(function (k) { return cols[k]; }));
    for (let end = bottom; end >= top; end -= chunk) {
      const start = Math.max(top, end - chunk + 1);
      const vals = sh.getRange(start, c0, end - start + 1, c1 - c0 + 1).getDisplayValues();
      for (let i = vals.length - 1; i >= 0; i--) {
        const rec = {};
        keys.forEach(function (k) { rec[k] = vals[i][cols[k] - c0]; });
        if (fn(start + i, rec) === false) return;
      }
    }
  }
}

/** 최근 days일 집하분: [{w: 운송장, o: 상품명칸(주문번호), n: 수하인명, a: 수하인기본주소, d: 집하일자}] */
function listLotte_(days) {
  const sh = sheet_(LOTTE_SHEET);
  const limit = Number(days) > 0 ? Number(days) : 5;
  const since = daysAgo_(limit);
  const out = [];
  let old = 0, header = false;
  scanLotte_(sh, function (row, r) {
    header = true;
    const w = String(r['운송장번호'] || '').replace(/[^0-9]/g, '');
    if (!w) return true;
    const d = ymd_(r['집하일자']) || ymd_(r['자료등록일']);
    if (d && d < since) {
      old++;
      return old < 300;                 // 오래된 줄이 300개 이어지면 그 위는 더 오래된 것 → 멈춤
    }
    old = 0;
    out.push({ w: w, o: String(r['상품명'] || ''), n: String(r['수하인명'] || ''), a: String(r['수하인기본주소'] || ''), d: d });
    return true;
  });
  out.reverse();
  return { items: out, header: header || lotteHeaders_(sh).length > 0 };
}

/** 바코드스캔 탭의 '처리결과'·'스캔시각' 칸 번호 (없으면 머리줄 오른쪽 빈 칸에 만듦) */
function scanCols_(sh) {
  const lastCol = Math.max(1, sh.getLastColumn());
  const head = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  let rc = head.indexOf(RESULT_HEAD) + 1, tc = head.indexOf(TIME_HEAD) + 1;
  let next = 1;
  for (let i = head.length - 1; i >= 0; i--) { if (String(head[i]).trim()) { next = i + 2; break; } }
  next = Math.max(next, 2);
  if (!rc) {
    rc = next;
    if (sh.getMaxColumns() < rc) sh.insertColumnsAfter(sh.getMaxColumns(), rc - sh.getMaxColumns());
    sh.getRange(1, rc).setValue(RESULT_HEAD);
    next = rc + 1;
  }
  if (!tc) {
    tc = Math.max(next, rc + 1);
    if (sh.getMaxColumns() < tc) sh.insertColumnsAfter(sh.getMaxColumns(), tc - sh.getMaxColumns());
    sh.getRange(1, tc).setValue(TIME_HEAD);
  }
  return { r: rc, t: tc };
}

/** 시트 줄이 모자라면 늘림 (구글 시트는 끝 줄을 넘어 쓰면 오류) */
function ensureRows_(sh, lastRow) {
  const max = sh.getMaxRows();
  if (lastRow > max) sh.insertRowsAfter(max, Math.max(lastRow - max, 1000));
}

/** 단순 트리거: 바코드스캔 탭 A칸에 찍으면(붙여넣기 포함) 그 줄 '스캔시각'에 날짜·시각 기록
 *  - 빠르게 찍어서 기록이 빠진 줄은 다음에 찍을 때 위 30줄 안에서 같이 채움
 *  - 남은 빈 줄이 200줄보다 적으면 1000줄 추가 */
function onEdit(e) {
  try {
    const rg = e && e.range;
    if (!rg) return;
    const sh = rg.getSheet();
    if (sh.getName() !== SCAN_SHEET || rg.getColumn() !== 1) return;
    const last = rg.getRow() + rg.getNumRows() - 1;
    if (sh.getMaxRows() - last < 200) sh.insertRowsAfter(sh.getMaxRows(), 1000);
    const r0 = Math.max(2, rg.getRow() - 30), r1 = last;
    if (r1 < r0) return;
    const cols = scanCols_(sh);
    const a = sh.getRange(r0, 1, r1 - r0 + 1, 1).getDisplayValues();
    const t = sh.getRange(r0, cols.t, r1 - r0 + 1, 1).getDisplayValues();
    const now = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm:ss');
    for (let i = 0; i < a.length; i++) {
      const v = String(a[i][0]).trim();
      if (!v || String(t[i][0]).trim()) continue;
      if (/^\d{4}\D{1,3}\d{1,2}\D{1,3}\d{1,2}$/.test(v)) continue;     // 날짜 줄은 시각 안 적음
      sh.getRange(r0 + i, cols.t).setValue(now);
    }
  } catch (err) {
    // 기록 실패해도 스캔은 그대로
  }
}

/** '처리결과' 칸이 비었거나 '엑셀 만듦'인 스캔 줄 (아래부터 읽고, 처리 끝난 줄이 3000개 이어지면 멈춤) */
function listScans_() {
  const sh = sheet_(SCAN_SHEET);
  const last = sh.getLastRow();
  if (last < 1) return { items: [] };
  const rc = scanCols_(sh).r;
  const out = [];
  let done = 0;
  for (let end = last; end >= 1; end -= 1000) {
    const start = Math.max(1, end - 999);
    const vals = sh.getRange(start, 1, end - start + 1, 1).getDisplayValues();
    const res = sh.getRange(start, rc, end - start + 1, 1).getDisplayValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      const a = String(vals[i][0] || '').trim();
      const b = String(res[i][0] || '').trim();
      if (!a) continue;
      if (b && b.indexOf('엑셀 만듦') !== 0) {
        if (/^\d{12}$/.test(a.replace(/\s/g, ''))) done++;
        if (done >= 3000) { out.reverse(); return { items: out, rc: rc }; }
        continue;
      }
      if (/^\d{12}$/.test(a.replace(/\s/g, ''))) done = 0;
      out.push({ r: start + i, v: a, b: b });
    }
  }
  out.reverse();
  return { items: out, rc: rc };
}

/** rows: "3-7,10,12-13" 형식, text: '처리결과' 칸에 적을 글 */
function markScans_(rows, text) {
  const sh = sheet_(SCAN_SHEET);
  const rc = scanCols_(sh).r;
  let n = 0;
  String(rows || '').split(',').forEach(function (part) {
    part = part.trim();
    if (!part) return;
    const ab = part.split('-');
    const a = parseInt(ab[0], 10), b = parseInt(ab.length > 1 ? ab[1] : ab[0], 10);
    if (!(a > 0) || !(b >= a)) return;
    const vals = [];
    for (let i = a; i <= b; i++) vals.push([text]);
    sh.getRange(a, rc, b - a + 1, 1).setValues(vals);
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
  if (rows.length) {
    ensureRows_(sh, sh.getLastRow() + rows.length);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, 3).setValues(rows);
  }
  return { added: rows.length };
}

/** 최근 days일 출력 기록: {주문번호: [시각, PC]} (가장 처음 출력한 때) */
function listPrinted_(days) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PRINT_SHEET);
  if (!sh || sh.getLastRow() < 2) return { items: {} };
  const limit = Number(days) > 0 ? Number(days) : 30;
  const since = daysAgo_(limit);
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues();
  const out = {};
  for (let i = vals.length - 1; i >= 0; i--) {
    const id = vals[i][0], t = vals[i][1];
    if (!id) continue;
    if (ymd_(t) < since) break;
    if (!out[id] || t < out[id][0]) out[id] = [t, vals[i][2]];
  }
  return { items: out };
}

/** 롯데 엑셀 올리기: payload {header:[...], rows:[[...]...]} — 이미 있는 운송장번호는 건너뜀 (운송장번호 칸만 읽음) */
function appendLotte_(payload, dry) {
  const sh = sheet_(LOTTE_SHEET);
  const header = payload.header || [];
  const rows = payload.rows || [];
  const wi = header.indexOf('운송장번호');
  if (wi < 0) throw new Error("롯데택배 엑셀이 아닙니다 ('운송장번호' 칸이 없음)");
  const have = {};
  const heads = lotteHeaders_(sh);
  const last = sh.getLastRow();
  heads.forEach(function (h, k) {
    const top = h.row + 1, bottom = k + 1 < heads.length ? heads[k + 1].row - 1 : last;
    const c = h.cols['운송장번호'];
    if (!c || bottom < top) return;
    sh.getRange(top, c, bottom - top + 1, 1).getDisplayValues().forEach(function (v) {
      const w = String(v[0] || '').replace(/[^0-9]/g, '');
      if (w) have[w] = true;
    });
  });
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
  ensureRows_(sh, sh.getLastRow() + data.length);
  sh.getRange(sh.getLastRow() + 1, 1, data.length, width).setValues(data);
  return { added: add.length, skipped: skipped };
}

// ---------------------------------------------------------------- 발송 건수
/** 바코드스캔 탭: 날짜 줄 기준으로 [{d:'yyyyMMdd', w:'12자리', row}] — 같은 송장은 처음 찍힌 날 하나만 */
function scanDays_(sh) {
  const last = sh.getLastRow();
  if (last < 1) return [];
  const tcol = scanCols_(sh).t;
  const vals = sh.getRange(1, 1, last, 1).getDisplayValues();
  const tv = sh.getRange(1, tcol, last, 1).getDisplayValues();
  const out = [], seen = {};
  let cur = '';
  for (let i = 0; i < vals.length; i++) {
    const a = String(vals[i][0] || '').trim();
    if (!a) continue;
    const digits = a.replace(/\s/g, '');
    if (/^\d{12}$/.test(digits)) {
      const d = ymd_(tv[i][0]) || cur;          // 스캔시각이 있으면 그 날짜, 없으면 위쪽 날짜 줄
      if (!d || seen[digits]) continue;
      seen[digits] = true;
      out.push({ d: d, w: digits, row: i + 1 });
    } else if (/\d{4}\D{1,3}\d{1,2}\D{1,3}\d{1,2}/.test(a)) {
      cur = ymd_(a);
    }
  }
  return out;
}

function dailySheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(DAILY_SHEET);
  if (!sh) {
    sh = ss.insertSheet(DAILY_SHEET);
    sh.appendRow(['날짜', '발송 건수']);
  }
  return sh;
}

function dailyMap_() {
  const sh = dailySheet_();
  const out = {};
  if (sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(function (v) {
      const d = ymd_(v[0]);
      if (d) out[d] = Number(String(v[1]).replace(/[^0-9]/g, '')) || 0;
    });
  }
  return out;
}

/** 기간 발송 건수: from/to 'yyyyMMdd'. list=1 이면 송장 목록(날짜·송장·상품명칸·수하인명)도 */
function shipCount_(from, to, list) {
  from = ymd_(from); to = ymd_(to);
  const days = {};
  const old = dailyMap_();
  Object.keys(old).forEach(function (d) { if (d >= from && d <= to) days[d] = old[d]; });
  const scans = scanDays_(sheet_(SCAN_SHEET));
  const items = [];
  scans.forEach(function (s) {
    if (s.d < from || s.d > to || old[s.d] != null) return;
    days[s.d] = (days[s.d] || 0) + 1;
    if (list) items.push({ d: s.d, w: s.w });
  });
  let total = 0;
  Object.keys(days).forEach(function (d) { total += days[d]; });
  const res = { days: days, total: total };
  if (list) {
    const info = {};
    const need = {};
    items.forEach(function (x) { need[x.w] = true; });
    scanLotte_(sheet_(LOTTE_SHEET), function (row, r) {
      const w = String(r['운송장번호'] || '').replace(/[^0-9]/g, '');
      if (need[w]) {
        const e = info[w] || { o: [], n: String(r['수하인명'] || '') };
        if (r['상품명'] && e.o.indexOf(String(r['상품명'])) < 0) e.o.push(String(r['상품명']));
        info[w] = e;
      }
      return true;
    });
    res.items = items.map(function (x) {
      const e = info[x.w] || { o: [], n: '' };
      return { d: x.d, w: x.w, o: e.o.join(', '), n: e.n };
    });
    res.missing = Object.keys(old).filter(function (d) { return d >= from && d <= to; }).length;   // 목록 없이 건수만 남은 날
  }
  return res;
}

// ---------------------------------------------------------------- 매달 자동 정리
/** (한 번만 실행) 매달 1일 새벽 자동 정리 켜기 */
function setupAutoCleanup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'monthlyCleanup') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('monthlyCleanup').timeBased().onMonthDay(1).atHour(3).create();
  dailySheet_();
  Logger.log('매달 1일 새벽 자동 정리를 켰습니다.');
}

function deleteRowSet_(sh, rows) {
  rows.sort(function (a, b) { return b - a; });
  let i = 0;
  while (i < rows.length) {
    let j = i;
    while (j + 1 < rows.length && rows[j + 1] === rows[j] - 1) j++;
    sh.deleteRows(rows[j], i === j ? 1 : (rows[i] - rows[j] + 1));
    i = j + 1;
  }
}

/** 3개월 지난 줄 지우기 (지우기 전에 날짜별 발송 건수는 '일별발송' 탭에) */
function monthlyCleanup() {
  const lock = LockService.getScriptLock();
  lock.waitLock(60000);
  try {
    const cut = monthsAgo_(KEEP_MONTHS);
    // 1) 바코드스캔: 날짜별 건수를 일별발송 탭에 남기고, 3개월 지난 줄(날짜 줄 포함) 지우기
    const sh = sheet_(SCAN_SHEET);
    const last = sh.getLastRow();
    if (last >= 1) {
      const tcol = scanCols_(sh).t;
      const vals = sh.getRange(1, 1, last, 1).getDisplayValues();
      const tv = sh.getRange(1, tcol, last, 1).getDisplayValues();
      const counts = {}, seen = {};
      const del = [];
      let cur = '', curRow = 0, keepDay = false;
      const dayRows = {};
      for (let i = 0; i < vals.length; i++) {
        const a = String(vals[i][0] || '').trim();
        const digits = a.replace(/\s/g, '');
        if (/\d{4}\D{1,3}\d{1,2}\D{1,3}\d{1,2}/.test(a) && !/^\d{12}$/.test(digits)) {
          cur = ymd_(a); curRow = i + 1;
          dayRows[curRow] = cur;
          continue;
        }
        const d = ymd_(tv[i][0]) || cur;            // 스캔시각 우선
        if (!d || d >= cut) {
          if (d && curRow && dayRows[curRow] && dayRows[curRow] < cut) dayRows[curRow] = 'KEEP';   // 남는 줄이 있는 날짜 줄은 남김
          continue;
        }
        if (/^\d{12}$/.test(digits)) {
          if (!seen[digits]) { seen[digits] = true; counts[d] = (counts[d] || 0) + 1; }
          del.push(i + 1);                              // 3개월 지난 줄은 처리 여부와 상관없이 지움 (건수는 위에서 남김)
        } else if (a) {
          del.push(i + 1);                              // 잘못 찍힌 번호 등
        }
      }
      Object.keys(dayRows).forEach(function (r) {
        const d = dayRows[r];
        if (d !== 'KEEP' && d < cut) del.push(Number(r));
      });
      const daily = dailySheet_();
      const have = dailyMap_();
      const add = Object.keys(counts).filter(function (d) { return have[d] == null; }).sort()
        .map(function (d) { return [d.slice(0, 4) + '-' + d.slice(4, 6) + '-' + d.slice(6, 8), counts[d]]; });
      if (add.length) {
        ensureRows_(daily, daily.getLastRow() + add.length);
        daily.getRange(daily.getLastRow() + 1, 1, add.length, 2).setValues(add);
      }
      deleteRowSet_(sh, del);
    }
    // 2) 롯데택배: 집하일 3개월 지난 줄 지우기
    const lt = sheet_(LOTTE_SHEET);
    const ldel = [];
    scanLotte_(lt, function (row, r) {
      const d = ymd_(r['집하일자']) || ymd_(r['자료등록일']);
      if (d && d < cut) ldel.push(row);
      return true;
    });
    deleteRowSet_(lt, ldel);
    // 3) 출력기록: 3개월 지난 줄 지우기
    const pr = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(PRINT_SHEET);
    if (pr && pr.getLastRow() >= 2) {
      const pdel = [];
      pr.getRange(2, 2, pr.getLastRow() - 1, 1).getDisplayValues().forEach(function (v, i) {
        if (ymd_(v[0]) && ymd_(v[0]) < cut) pdel.push(i + 2);
      });
      deleteRowSet_(pr, pdel);
    }
    return { cut: cut };
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- 웹 앱
function out_(e, obj) {
  const cb = e && e.parameter && e.parameter.callback;
  const json = JSON.stringify(obj);
  if (cb) return ContentService.createTextOutput(cb + '(' + json + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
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
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (p.action === 'ping') {
      const trig = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'monthlyCleanup'; });
      res = { version: SCRIPT_VERSION, lotte: !!ss.getSheetByName(LOTTE_SHEET), scan: !!ss.getSheetByName(SCAN_SHEET),
              cleanup: trig };
    }
    else if (p.action === 'listLotte') res = listLotte_(p.days);
    else if (p.action === 'listScans') res = listScans_();
    else if (p.action === 'listPrinted') res = listPrinted_(p.days);
    else if (p.action === 'shipCount') res = shipCount_(p.from, p.to, p.list === '1');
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
