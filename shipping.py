# -*- coding: utf-8 -*-
"""배송 처리 (배송 탭)
- 배송 시트(구글): '롯데택배' 탭 = 롯데 엑셀(운송장번호 ↔ 상품명 칸의 카페24 주문번호),
                   '바코드스캔' 탭 = A칸 스캔 (B~E칸 VLOOKUP 등은 사용자 칸, 건드리지 않음),
                   머리줄 '처리결과' 칸 = 처리 결과, '스캔시각' 칸 = 찍은 시각(Apps Script가 자동 기록)
- 스캔된 송장의 카페24 주문 중 '배송준비중' 품목만 → 카페24 일괄배송 CSV(주문번호, 품목별 주문번호, 운송장번호)
"""
import csv
import datetime as dt
import re
import socket
import time
from pathlib import Path

import courier as C
import order_print as op

ORDER_RE = re.compile(r"\d{8}-\d{7}")
SHIP_OK = {"N20"}                                   # 배송준비중
STATUS_NAMES = {"N00": "입금전", "N10": "상품준비중", "N20": "배송준비중", "N21": "배송대기", "N22": "배송보류",
                "N30": "배송중", "N40": "배송완료", "N50": "구매확정",
                "C00": "취소신청", "C10": "취소접수", "C11": "취소접수", "C34": "취소처리중", "C35": "취소처리중",
                "C36": "취소처리중", "C40": "취소완료", "C41": "취소완료", "C47": "입금전취소", "C48": "입금전취소",
                "C49": "입금전취소",
                "R00": "반품신청", "R10": "반품접수", "R12": "반품보류", "R13": "반품접수", "R30": "반품수거",
                "R34": "반품처리중", "R36": "반품처리중", "R40": "반품완료", "R41": "반품완료",
                "E00": "교환신청", "E10": "교환접수", "E12": "교환보류", "E13": "교환보류", "E20": "교환준비",
                "E30": "교환수거", "E32": "교환처리중", "E34": "교환처리중", "E36": "교환처리중", "E40": "교환완료",
                "E41": "교환완료"}
SHIPPED = {"N30", "N40", "N50"}
EXCEL_MARK = "엑셀 만듦"
DONE_MARK = "처리됨"
OUT_DIR = Path(__file__).resolve().parent / "택배발송 파일"


def st_name(code):
    return STATUS_NAMES.get(str(code or ""), str(code or "-"))


def pc_name():
    try:
        return socket.gethostname() or "PC"
    except Exception:
        return "PC"


def ship_url(cfg):
    return (cfg or {}).get("ship_sheet_url", "").strip()


# ---------------------------------------------------------------- 구글 시트
def load_sheet(cfg, days):
    url = ship_url(cfg)
    if not url:
        raise C.SheetError("배송 시트 주소가 없습니다. 관리 탭 '배송 시트 주소'에 넣어 주세요.")
    lotte = C.sheet_call(url, "listLotte", retries=2, days=int(days))
    scans = C.sheet_call(url, "listScans", retries=2)
    if "rc" not in scans:
        # 예전 Apps Script(v4 이하)는 B칸에 결과를 적어 VLOOKUP 칸을 덮어씀 → 새 버전 배포 전엔 진행 안 함
        raise RuntimeError("배송 시트의 Apps Script가 예전 버전입니다.\n"
                           "B칸(VLOOKUP)을 덮어쓰지 않도록 바뀐 새 코드를 붙여넣고 '새 버전'으로 배포한 뒤 다시 해 주세요.\n"
                           "(관리 탭 → 배송 시트 → 연결 확인에서 버전을 볼 수 있습니다)")
    return lotte.get("items", []), scans.get("items", []), lotte.get("header", True)


def rows_text(rows):
    """[3,4,5,9] → '3-5,9'"""
    rows = sorted(set(int(r) for r in rows))
    out, i = [], 0
    while i < len(rows):
        j = i
        while j + 1 < len(rows) and rows[j + 1] == rows[j] + 1:
            j += 1
        out.append(f"{rows[i]}-{rows[j]}" if j > i else str(rows[i]))
        i = j + 1
    return ",".join(out)


def mark_rows(cfg, rows, text):
    rows = sorted(set(rows))
    if not rows:
        return 0
    url, n = ship_url(cfg), 0
    for k in range(0, len(rows), 300):                # 주소 길이 제한 때문에 나눠 보냄
        r = C.sheet_call(url, "markScans", retries=2, rows=rows_text(rows[k:k + 300]), text=text)
        n += int(r.get("marked", 0))
    return n


# ---------------------------------------------------------------- 스캔 정리
def build_scan(lotte_items, scan_items):
    """돌려줌: dict
      waybills: {송장: {"orders": [주문번호...], "name": 수하인, "date": 집하일, "rows": [줄...], "excel": bool, "first": 순서}}
      other_wb: {송장: rows} 카페24 아닌 송장 (다른 판매처·추가배송 등)
      unknown: {송장: rows} 롯데 탭(최근 N일)에 없는 12자리
      bad: [rows] 12자리가 아닌 숫자 (잘못 찍힘), dates: 날짜 줄 수"""
    lotte = {}
    for it in lotte_items:
        w = re.sub(r"\D", "", str(it.get("w", "")))
        if not w:
            continue
        e = lotte.setdefault(w, {"orders": [], "name": "", "addr": "", "date": "", "other": False, "raw": ""})
        e["raw"] = e["raw"] or str(it.get("o", "")).strip()
        found = ORDER_RE.findall(str(it.get("o", "")))
        for o in found:
            if o not in e["orders"]:
                e["orders"].append(o)
        if not found:
            e["other"] = True
        e["name"] = e["name"] or str(it.get("n", ""))
        e["addr"] = e["addr"] or str(it.get("a", ""))
        e["date"] = max(e["date"], str(it.get("d", "")))
    res = {"waybills": {}, "other_wb": {}, "unknown": {}, "bad": [], "dates": 0, "bad_samples": [], "lotte": lotte}
    for n, s in enumerate(scan_items):
        raw = str(s.get("v", "")).strip()
        row = int(s.get("r"))
        excel = str(s.get("b", "")).startswith(EXCEL_MARK)
        digits = re.sub(r"\D", "", raw)
        if not digits or re.fullmatch(r"\d{4}[-./]\d{1,2}[-./]\d{1,2}.*", raw) or re.search(r"[가-힣a-zA-Z]", raw):
            res["dates"] += 1
            continue
        if len(digits) != 12 or digits != raw.replace(" ", ""):
            res["bad"].append(row)
            if len(res["bad_samples"]) < 8:
                res["bad_samples"].append(raw)
            continue
        info = lotte.get(digits)
        if not info:
            res["unknown"].setdefault(digits, []).append(row)
            continue
        if not info["orders"]:
            res["other_wb"].setdefault(digits, []).append(row)
            continue
        w = res["waybills"].setdefault(digits, {"orders": info["orders"], "name": info["name"], "date": info["date"],
                                                "rows": [], "excel": False, "first": n})
        w["rows"].append(row)
        w["excel"] = w["excel"] or excel
    return res


def _k(s):
    return re.sub(r"\s+", "", str(s or ""))


def bundle_candidates(scan):
    """찍힌 송장의 받는 분(이름+기본주소)과 같은데 송장이 안 찍힌 롯데 줄의 카페24 주문.
    (묶음배송은 주문마다 송장이 따로 나오고 상자에는 하나만 붙이므로) 돌려줌: {찍힌 송장: [(주문, 그 주문의 송장)]}"""
    scanned = set(scan["waybills"]) | set(scan["unknown"]) | set(scan["other_wb"])
    by_person = {}
    for w, e in scan["lotte"].items():
        if e["orders"] and e["name"]:
            by_person.setdefault((_k(e["name"]), _k(e["addr"])), []).append(w)
    in_scan = {o for i in scan["waybills"].values() for o in i["orders"]}
    out = {}
    for w, info in scan["waybills"].items():
        e = scan["lotte"].get(w) or {}
        for w2 in by_person.get((_k(e.get("name")), _k(e.get("addr"))), []):
            if w2 == w or w2 in scanned:
                continue
            for o in scan["lotte"][w2]["orders"]:
                if o not in in_scan and o not in [x for x, _ in out.get(w, [])]:
                    out.setdefault(w, []).append((o, w2))
    return out


# ---------------------------------------------------------------- 카페24 확인 → 표 줄
def fetch_raw(cfg, token, ids, progress=None):
    """주문 원본 (취소 품목 포함, 상태 그대로). 돌려줌: {주문번호: 주문}"""
    ids = list(dict.fromkeys(ids))
    got = {}
    for k in range(0, len(ids), op.BATCH):
        chunk = ids[k:k + op.BATCH]
        try:
            got.update(op._fetch_batch(cfg, token, chunk))
        except Exception as e:
            op.log.warning(f"[배송] 묶음 조회 실패 → 한 건씩: {e}")
        for oid in chunk:
            if oid not in got:
                o = op._fetch_one(cfg, token, oid)
                if o:
                    got[oid] = o
                time.sleep(0.1)
        if progress:
            progress(min(k + op.BATCH, len(ids)), len(ids))
    return got


NAVER_PLACES = {"NCHECKOUT": "네이버페이", "shopn": "스마트스토어"}   # 서로 같은 송장을 못 씀


def place_of(o):
    return str((o or {}).get("order_place_id") or "")


def place_name(o):
    pid = place_of(o)
    if pid in ("", "cafe24", "self", "mobile"):
        return "카페24"
    return op.PLACE_NAMES.get(pid, pid)


def conflict(a, b):
    """같은 송장을 함께 쓸 수 없는 경로 조합 (네이버페이 ↔ 스마트스토어)"""
    pa, pb = place_of(a), place_of(b)
    return pa in NAVER_PLACES and pb in NAVER_PLACES and pa != pb


def rkey(o):
    rcv = ((o or {}).get("receivers") or [{}])[0] or {}
    return (_k(rcv.get("name")), _k(rcv.get("address_full")))


def mmdd(s):
    """'20261215' 또는 '2026-12-15T16:02:11+09:00' → '12/15' / '12/15 16:02'"""
    s = str(s or "")
    d = re.sub(r"\D", "", s)
    if len(d) >= 12:
        return f"{d[4:6]}/{d[6:8]} {d[8:10]}:{d[10:12]}"
    if len(d) >= 8:
        return f"{d[4:6]}/{d[6:8]}"
    return s


def ship_items(o):
    return [i.get("order_item_code") for i in (o or {}).get("items") or [] if str(i.get("order_status")) in SHIP_OK]


def _line(**kw):
    ln = {"waybill": "", "order": "", "name": "", "items": [], "status": "", "note": "", "kind": "ok", "check": False,
          "rows": [], "bundle": None, "excel": False, "extra_wb": [], "own_wb": "", "group": 0, "place": "",
          "role": "scan"}
    ln.update(kw)
    return ln


def plan(scan, orders, remaining=None, printed=None):
    """표에 보일 줄 목록 (송장마다 한 묶음, 묶음 있는 송장이 맨 위).
    kind: ok 배송 / claim 취소·반품 신청 / bundle 묶음 후보(송장 있음, 기본 체크) / nowb 송장 없는 같은 받는 분 주문
    (기본 해제) / conflict 네이버페이↔스마트스토어라 같은 송장 불가(자체배송) / shipped·extra·wait 건너뜀 / err"""
    printed = printed or {}
    pknown = bool(printed)          # 출력 기록이 하나도 없으면 (출력 PC가 아직 안 보냄) '모름'
    remaining = remaining or {}
    lotte_orders = {o for e in scan["lotte"].values() for o in e["orders"]}
    groups, owner, used = [], {}, set()
    wbs = sorted(scan["waybills"].items(), key=lambda kv: kv[1]["first"])
    for w, info in wbs:
        for o in info["orders"]:
            owner.setdefault(o, w)
    cand = bundle_candidates(scan)
    for gi, (w, info) in enumerate(wbs):
        g = []
        n_orders = len(info["orders"])
        base = None
        for k, oid in enumerate(info["orders"], 1):
            ln = _line(waybill=w, order=oid, name=info["name"], rows=info["rows"], excel=info["excel"], group=gi,
                       bundle=(k, n_orders) if n_orders > 1 else None)
            if owner[oid] != w:
                ln.update(kind="extra", status="-", note=f"추가 상자 (주문은 송장 {owner[oid]}로 처리)")
                g.append(ln)
                continue
            o = orders.get(oid)
            used.add(oid)
            if not o:
                ln.update(kind="err", status="찾을 수 없음", note="카페24에서 주문을 찾지 못함")
                g.append(ln)
                continue
            base = base or o
            rcv = (o.get("receivers") or [{}])[0] or {}
            items = o.get("items") or []
            sts = [str(i.get("order_status") or "") for i in items]
            ok_items = ship_items(o)
            claim = [s for s in sts if s[:1] in ("C", "R", "E") and s not in ("C40", "C41", "C47", "C48", "C49")]
            ln.update(name=rcv.get("name") or ln["name"], status=" · ".join(sorted(set(st_name(s) for s in sts))) or "-",
                      items=ok_items, place=place_name(o))
            if base is not o and conflict(base, o):
                ln.update(kind="conflict", check=False,
                          note=f"{place_name(o)} — 같은 송장 불가 → 카페24에서 자체배송으로 처리")
            elif ok_items:
                ln.update(kind="ok", check=True)
                notes = []
                if claim:
                    ln["kind"] = "claim"
                    notes.append(f"{'·'.join(sorted(set(st_name(s) for s in claim)))} 있음 — 상자가 나갔으면 체크 유지")
                left = len(items) - len(ok_items)
                if left and not claim:
                    notes.append(f"배송준비중 아닌 품목 {left}개는 빠짐")
                if ln["excel"]:
                    notes.append("엑셀 만들었지만 아직 배송준비중 (업로드 확인)")
                ln["note"] = " / ".join(notes)
            elif any(s in SHIPPED for s in sts) and all(s in SHIPPED or s[:1] in ("C", "R", "E") for s in sts):
                if claim:   # 나머지 품목은 이미 나갔고, 남은 건 취소·반품 진행 중 → 할 일 없음
                    ln.update(kind="shipped", mark="배송 확인 (취소·반품 진행 품목 있음)",
                              note=f"이미 배송됨 · {'·'.join(sorted(set(st_name(s) for s in claim)))} 품목 있음 (건너뜀)")
                else:
                    ln.update(kind="shipped", note="이미 배송됨 (건너뜀)")
            elif claim:
                ln.update(kind="claim", note=f"{'·'.join(sorted(set(st_name(s) for s in claim)))} — 배송할 품목 없음")
            elif o.get("canceled") == "T" or (sts and all(s.startswith("C4") for s in sts)):
                ln.update(kind="shipped", mark="취소됨", note="취소된 주문 (건너뜀)")
            else:
                ln.update(kind="wait", note="배송준비중 품목 없음 (건너뜀)")
            g.append(ln)
        # 묶음 후보 (같은 받는 분) — 찍힌 주문이 아직 보낼 수 있을 때만
        if base is not None and any(x["kind"] in ("ok", "claim") for x in g):
            bkey, wdate = rkey(base), info.get("date", "")
            for oid, w2 in cand.get(w, []):
                o = orders.get(oid)
                if not o or oid in used or rkey(o) != bkey or not ship_items(o):
                    continue
                used.add(oid)
                d2 = scan["lotte"].get(w2, {}).get("date", "")
                other_day = bool(d2 and wdate and d2 != wdate)
                ln = _line(waybill=w, order=oid, name=((o.get("receivers") or [{}])[0] or {}).get("name") or "",
                           items=ship_items(o), rows=info["rows"], group=gi, own_wb=w2, place=place_name(o),
                           role="cand", other_day=other_day,
                           status=" · ".join(sorted(set(st_name(i.get("order_status")) for i in o.get("items") or []))))
                if conflict(base, o):
                    ln.update(kind="conflict", check=False,
                              note=f"{place_name(o)} — 같은 송장 불가 → 카페24에서 자체배송으로 처리")
                else:
                    ln.update(kind="bundle", check=True,
                              note=f"묶음 후보 · 송장 {w2}({mmdd(d2) or '?'} 발행"
                                   + (" · 다른 날 송장" if other_day else "") + ") 안 찍힘")
                g.append(ln)
            for oid, o in remaining.items():
                if oid in used or oid in lotte_orders or rkey(o) != bkey or not ship_items(o):
                    continue
                used.add(oid)
                pr = printed.get(oid)
                ptxt = (f"{mmdd(pr[0])} 출력함({pr[1]})" if pr else
                        "출력 기록 없음 — 아직 안 뽑았을 수 있음" if pknown else "출력 여부 모름(출력 기록 없음)")
                ln = _line(waybill=w, order=oid, name=((o.get("receivers") or [{}])[0] or {}).get("name") or "",
                           items=ship_items(o), rows=info["rows"], group=gi, place=place_name(o), role="cand",
                           printed=bool(pr),
                           status=" · ".join(sorted(set(st_name(i.get("order_status")) for i in o.get("items") or []))))
                if conflict(base, o):
                    ln.update(kind="conflict", check=False,
                              note=f"{place_name(o)} · 송장 없음 — 같은 송장 불가 → 자체배송으로 처리 · {ptxt}")
                else:
                    ln.update(kind="nowb", check=False,
                              note=f"송장 없음 · {mmdd(o.get('order_date'))} 주문 · {ptxt}")
                g.append(ln)
        groups.append(g)
    # 같은 주문이 다른 송장에도 찍혔으면 표시
    flat = [ln for g in groups for ln in g]
    for ln in flat:
        if ln["kind"] not in ("extra",) and ln["role"] == "scan":
            ln["extra_wb"] = [x["waybill"] for x in flat if x["order"] == ln["order"] and x["kind"] == "extra"]
            if ln["extra_wb"]:
                ln["note"] = (ln["note"] + " / " if ln["note"] else "") + f"추가 상자 {len(ln['extra_wb'])}개"

    def rank(g):
        kinds = {x["kind"] for x in g}
        if kinds & {"bundle", "nowb", "conflict"}:
            return 0
        if kinds & {"claim", "err"}:
            return 1
        if kinds & {"ok"}:
            return 2
        return 3
    groups.sort(key=rank)
    return [ln for g in groups for ln in g]


def review_lines(lines):
    """확인 창에 보일 줄: 묶음 있는 송장의 모든 줄 + 취소·반품 신청 줄"""
    gids = {ln["group"] for ln in lines if ln["kind"] in ("bundle", "nowb", "conflict")}
    return [ln for ln in lines if ln["group"] in gids or ln["kind"] == "claim"]


def fetch_remaining(cfg, token, days=14):
    """카페24 배송준비중·배송대기·배송보류 주문 (송장 없는 같은 받는 분 주문·묶음 칸용) {주문번호: 주문}"""
    c = dict(cfg)
    c["order_status"], c["lookback_days"] = ["N20", "N21", "N22"], max(int(days), 14)   # 묶음 칸에 보류·대기도 보여줌
    return {o["order_id"]: o for o in op.fetch_orders(c, token, raw=True) if o.get("canceled") != "T"}


def load_printed(cfg, days=30):
    """출력 기록: 배송 시트 '출력기록' 탭 + 이 PC 기록. 돌려줌: ({주문: [시각, PC]}, 시트 코드가 예전 버전인지)"""
    out, old = {}, False
    try:
        out = dict(C.sheet_call(ship_url(cfg), "listPrinted", retries=2, days=int(days)).get("items", {}))
    except C.SheetError as e:
        old = "알 수 없는 요청" in str(e)
        if not old:
            op.log.warning(f"[배송] 출력 기록 읽기 실패: {e}")
    for oid, t in (op.read_json(op.PRINTED_FILE, {}) or {}).items():
        out.setdefault(oid, [str(t), pc_name()])
    return out, old


# ---------------------------------------------------------------- 출력 기록 공유 (출력한 PC → 배송 시트)
SHARE_PENDING = Path(__file__).resolve().parent / "data" / "print_share_pending.json"


def share_printed(cfg, ids):
    """주문서 출력 후 호출. 실패해도 출력에는 영향 없음 — 다음 출력 때 같이 다시 보냄."""
    if not ship_url(cfg):
        return
    pend = op.read_json(SHARE_PENDING, [])
    t = dt.datetime.now().isoformat(timespec="seconds")
    pend.append({"ids": list(dict.fromkeys(ids)), "t": t})
    op.write_json(SHARE_PENDING, pend)
    left = []
    for k, e in enumerate(pend):
        try:
            for j in range(0, len(e["ids"]), 200):
                C.sheet_call(ship_url(cfg), "addPrinted", retries=1, ids=",".join(e["ids"][j:j + 200]),
                             t=e["t"], pc=pc_name())
        except Exception as ex:
            op.log.warning(f"[출력 기록 공유] 배송 시트에 못 적음 (다음에 다시): {ex}")
            left = pend[k:]
            break
    op.write_json(SHARE_PENDING, left)


def selected(lines):
    return [ln for ln in lines if ln["check"] and ln["items"] and ln["kind"] not in ("conflict", "done")]


def write_csv(lines, path=None):
    """카페24 일괄배송 CSV (주문번호, 품목별 주문번호, 운송장번호 · 한글 윈도우 형식)"""
    sel = selected(lines)
    if not sel:
        raise ValueError("배송할 주문이 없습니다.")
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    path = Path(path) if path else OUT_DIR / f"일괄배송_{dt.datetime.now():%Y%m%d_%H%M}.csv"
    n = 0
    with open(path, "w", encoding="cp949", errors="replace", newline="") as f:
        w = csv.writer(f, lineterminator="\r\n")
        w.writerow(["주문번호", "품목별 주문번호", "운송장번호"])
        for ln in sel:
            for code in ln["items"]:
                w.writerow([ln["order"], code, ln["waybill"]]); n += 1
    return path, len(sel), n


# ---------------------------------------------------------------- 카페24에 바로 배송 처리
DIRECT_MARK = "처리됨(바로 보냄)"


def other_list(scan):
    """카페24 아닌 송장 → [(송장, 롯데 주문번호 칸, 쿠팡?)] — 15자리 숫자 주문번호는 쿠팡 주문"""
    out = []
    for w in scan.get("other_wb", {}):
        raw = (scan.get("lotte", {}).get(w) or {}).get("raw", "")
        out.append((w, raw, bool(re.fullmatch(r"\d{15}", raw))))
    return out


def lotte_code(cfg, token, orders=None):
    """카페24의 롯데택배 배송업체 코드 — 이미 롯데로 배송된 품목에서 알아냄 (설정에 저장해 다음부터 그대로 씀)"""
    if cfg.get("lotte_company_code"):
        return cfg["lotte_company_code"]

    def find(os_):
        for o in os_:
            for it in (o.get("items") or []):
                name, code = str(it.get("shipping_company_name") or ""), str(it.get("shipping_company_code") or "")
                if code and "롯데" in name:
                    return code
        return None
    code = find((orders or {}).values())
    if not code:
        today = dt.date.today()
        data = op.api_get(cfg, token, "/admin/orders", {
            "start_date": (today - dt.timedelta(days=30)).isoformat(), "end_date": today.isoformat(),
            "order_status": "N30,N40", "embed": "items", "limit": 50})
        code = find(data.get("orders", []))
    if not code:
        raise RuntimeError("카페24의 롯데택배 배송업체 코드를 찾지 못했습니다.\n"
                           "최근 30일 안에 롯데택배로 배송된 주문이 있어야 자동으로 알 수 있습니다.")
    cfg["lotte_company_code"] = code
    try:
        c = op.read_json(op.CONFIG_FILE, {}) or {}
        c["lotte_company_code"] = code
        op.write_json(op.CONFIG_FILE, c)
    except Exception as e:
        op.log.warning(f"[배송] 롯데 코드 저장 못함: {e}")
    return code


def _err_text(res):
    if isinstance(res, dict):
        e = res.get("error") or {}
        return str(e.get("message") or e or res)[:200]
    return str(res)[:200]


def ship_one(cfg, token, ln, code):
    """주문 하나를 송장번호 + 롯데택배 + 배송중으로. 돌려줌: (성공?, 설명)"""
    body = {"shop_no": 1, "request": {"tracking_no": ln["waybill"], "shipping_company_code": code,
                                      "status": "shipping", "order_item_code": list(ln["items"])}}
    st, res = op.api_post(cfg, token, f"/admin/orders/{ln['order']}/shipments", body)
    if st in (200, 201):
        return True, "배송중 처리됨"
    if st == 403:
        return False, "권한 없음(403) — 관리 탭에서 다시 인증해 주세요"
    return False, f"실패({st}): {_err_text(res)}"


def rows_to_mark(scan, lines, done_orders):
    """시트 '처리결과' 칸에 적을 줄. 돌려줌: (이번에 처리한 송장 줄, {적을 글: 이미 끝난 송장 줄})
    - 송장의 주문이 모두 이번 처리·이미 배송·추가 상자·묶음 후보면 그 송장 줄 전부
    - 이번 처리 없이 끝난 송장: 모두 취소면 '취소됨', 취소·반품 진행 품목이 있으면 그 표시, 아니면 '배송 확인'"""
    by_wb = {}
    for ln in lines:
        by_wb.setdefault(ln["waybill"], []).append(ln)
    now, old = [], {}
    for w, lns in by_wb.items():
        if w not in scan["waybills"]:
            continue
        if not all(ln["order"] in done_orders or ln["kind"] in ("shipped", "extra", "bundle", "nowb", "conflict")
                   or ln["role"] == "cand" for ln in lns):
            continue
        if any(ln["order"] in done_orders for ln in lns):
            now.extend(scan["waybills"][w]["rows"])
        else:
            marks = [ln.get("mark") for ln in lns if ln["role"] == "scan" and ln["kind"] == "shipped"]
            if marks and all(m == "취소됨" for m in marks):
                text = "취소됨"
            else:
                text = next((m for m in marks if m and m != "취소됨"), "배송 확인")
            old.setdefault(text, []).extend(scan["waybills"][w]["rows"])
    return now, old


def stamp(text):
    return f"{text} {dt.datetime.now():%m/%d %H:%M} {pc_name()}"


def order_ids(scan):
    """카페24에서 확인할 주문: 찍힌 송장의 주문 + 묶음 후보 주문"""
    ids = [o for _, i in sorted(scan["waybills"].items(), key=lambda kv: kv[1]["first"]) for o in i["orders"]]
    for lst in bundle_candidates(scan).values():
        ids += [o for o, _ in lst]
    return list(dict.fromkeys(ids))


# ---------------------------------------------------------------- 롯데 엑셀 올리기 (끌어다 놓기)
LOTTE_DONE_DIR = OUT_DIR / "롯데엑셀_올림"
LOTTE_KEEP_DAYS = 7
LOTTE_LAST = Path(__file__).resolve().parent / "data" / "lotte_upload.json"


def _cell(v):
    """엑셀 값 → 시트에 넣을 값 (숫자는 숫자 그대로 — 바코드스캔 탭 VLOOKUP이 숫자로 맞춰지게)"""
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%Y-%m-%d %H:%M:%S") if isinstance(v, dt.datetime) and (v.hour or v.minute) else f"{v:%Y-%m-%d}"
    s = str(v)
    if re.fullmatch(r"[1-9]\d{0,14}", s.strip()):       # 송장번호·날짜처럼 숫자만 → 숫자 (붙여넣기와 같게, 0으로 시작하는 전화번호는 글자 그대로)
        return int(s.strip())
    return s


def read_lotte_file(path):
    """롯데택배 엑셀(.xlsx/.xlsm/.csv) → (머리줄, 줄들). 머리줄이 여러 번 있으면 건너뜀"""
    path = Path(path)
    suf = path.suffix.lower()
    if suf in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        ws.reset_dimensions()          # 롯데 엑셀은 크기 정보가 'A1:A1'로 잘못 적혀 있어 첫 칸만 읽히는 문제 방지
        raw = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    elif suf == ".csv":
        data = path.read_bytes()
        for enc in ("utf-8-sig", "cp949"):
            try:
                text = data.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            raise ValueError("파일 글자를 읽지 못했습니다.")
        raw = list(csv.reader(text.splitlines()))
    elif suf == ".xls":
        raise ValueError("예전 엑셀 형식(.xls)입니다. 엑셀에서 열어 '다른 이름으로 저장 → Excel 통합 문서(.xlsx)'로 저장한 뒤 넣어 주세요.")
    else:
        raise ValueError("엑셀 파일(.xlsx)만 넣을 수 있습니다.")
    header, rows = None, []
    for r in raw:
        vals = [_cell(v) for v in r]
        while vals and vals[-1] == "":
            vals.pop()
        if not vals:
            continue
        if "운송장번호" in [str(v).strip() for v in vals]:
            if header is None:
                header = [str(v).strip() for v in vals]
            continue
        if header is not None:
            rows.append(vals)
    if header is None:
        raise ValueError("롯데택배 엑셀이 아닙니다 ('운송장번호' 칸이 없음).")
    wi = header.index("운송장번호")
    rows = [r for r in rows if len(r) > wi and re.sub(r"\D", "", str(r[wi]))]
    return header, rows


def sheet_post(cfg, action, body, **params):
    """배송 시트에 큰 자료 보내기 (POST). 응답은 sheet_call과 같은 형식"""
    import json as _json
    import requests
    url = ship_url(cfg)
    if not url:
        raise C.SheetError("배송 시트 주소가 없습니다. 관리 탭 '배송 시트 주소'에 넣어 주세요.")
    last = ""
    for attempt in range(3):
        try:
            r = requests.post(url, params={**params, "action": action}, timeout=(10, 120),
                              data=_json.dumps(body, ensure_ascii=False).encode("utf-8"),
                              headers={"Content-Type": "text/plain; charset=utf-8"})
        except requests.RequestException as e:
            last = f"인터넷 연결 오류 ({type(e).__name__})"
            time.sleep(1.5 * (attempt + 1))
            continue
        if r.status_code != 200:
            last = f"구글 응답 오류 {r.status_code}"
            time.sleep(1.5 * (attempt + 1))
            continue
        text = r.text.strip()
        m = re.match(r"^[\w.]+\((.*)\);?\s*$", text, re.S)
        try:
            data = _json.loads(m.group(1) if m else text)
        except (ValueError, AttributeError):
            if "doPost" in text or "<html" in text[:200].lower():
                raise C.SheetError("배송 시트 Apps Script가 예전 버전입니다. 새 코드를 붙여넣고 '새 버전'으로 다시 배포해 주세요.")
            last = "응답을 읽을 수 없음"
            continue
        if not data.get("ok", False):
            err = str(data.get("error") or "알 수 없음")
            if "알 수 없는 요청" in err:
                err += " — 배송 시트 Apps Script를 새 버전으로 다시 배포해 주세요."
            raise C.SheetError(f"구글 시트 오류: {err}")
        return data
    raise C.SheetError(f"배송 시트 연결 실패: {last}. 잠시 후 다시 시도해 주세요.")


def upload_lotte(cfg, header, rows, dry=False):
    """돌려줌: {'added' 또는 'would': 올릴(올린) 줄 수, 'skipped': 이미 있어서 건너뛴 줄 수}"""
    return sheet_post(cfg, "appendLotte", {"header": header, "rows": rows}, dry="1" if dry else "0")


def move_uploaded(path):
    """다 올린 파일 → 택배발송 파일/롯데엑셀_올림 (7일 뒤 자동 삭제)"""
    path = Path(path)
    LOTTE_DONE_DIR.mkdir(parents=True, exist_ok=True)
    dst = LOTTE_DONE_DIR / f"{dt.datetime.now():%Y%m%d_%H%M%S}_{path.name}"
    try:
        import shutil
        shutil.move(str(path), str(dst))
        return dst
    except OSError as e:
        op.log.warning(f"[롯데 엑셀] 파일을 옮기지 못함 (그대로 둠): {e}")
        return None


def clean_uploaded():
    if not LOTTE_DONE_DIR.exists():
        return
    cut = time.time() - LOTTE_KEEP_DAYS * 86400
    for f in LOTTE_DONE_DIR.iterdir():
        try:
            if f.is_file() and f.stat().st_mtime < cut:
                f.unlink()
        except OSError:
            pass


def save_last_upload(name, n):
    op.write_json(LOTTE_LAST, {"t": dt.datetime.now().isoformat(timespec="seconds"), "name": name, "n": n,
                               "pc": pc_name()})


def last_upload():
    return op.read_json(LOTTE_LAST, None)


def _ymd(s):
    d = re.sub(r"\D", "", str(s or ""))
    return d[:8] if len(d) >= 8 else ""


def bundle_panel(lines, orders, remaining, printed, scan=None):
    """배송 탭 '묶음배송 확인' 칸: 찍힌 상자 고객 중 **할 일이 남은** 고객만
    - 표의 묶음 후보·송장 없는 주문·자체배송 줄 (아직 처리 전)
    - 같은 고객의 아직 안 나간 주문 중 상자 송장 발행일 이전에 들어온 주문 (이후 주문은 다음 출고 때 나가므로 안 보임)
    돌려줌: [{'name', 'entries': [{'order','mark','text','todo','tag'}], 'copy', 'rows', 'can_hide'}]"""
    printed = printed or {}
    out, seen_keys = [], set()
    groups = {}
    for ln in lines:
        groups.setdefault(ln["group"], []).append(ln)
    for gi, g in groups.items():
        base = next((orders.get(ln["order"]) for ln in g if ln["role"] == "scan" and orders.get(ln["order"])), None)
        if not base:
            continue
        key = rkey(base)
        if key in seen_keys:
            continue
        seen_keys.add(key)
        box_day = ""
        if scan:
            box_day = max((scan["waybills"].get(ln["waybill"], {}).get("date", "") for ln in g if ln["role"] == "scan"),
                          default="")
        entries, ids, todo = [], [], 0
        scanned = [orders.get(x["order"]) for x in g if x["role"] == "scan" and orders.get(x["order"])]
        for ln in g:
            if ln["kind"] == "extra" or ln["order"] in ids:
                continue
            if ln["role"] == "scan":
                if ln["kind"] in ("shipped", "done"):
                    e = ("✔", "배송됨" if ln["kind"] == "shipped" else "이번에 엑셀로 처리함", "", "dim")
                elif ln["kind"] == "conflict":
                    e = ("⚠", "아직 배송준비중", f"→ 자체배송(직접전달) 처리 · {ln['place']}", "hold")
                    todo += 1
                else:
                    e = ("✔", "이번에 배송", "", "ok")
            elif ln["kind"] == "done":
                e = ("✔", "이번에 엑셀로 처리함", "", "dim")
            elif ln["kind"] == "bundle":
                e = ("⚠", f"송장 따로 있음(…{ln['own_wb'][-4:]}), 안 찍힘", "→ 상자에 같이 넣었으면 체크 유지", "warn")
                todo += 1
            elif ln["kind"] == "nowb":
                pr = printed.get(ln["order"])
                e = ("⚠", "송장 없음" + (f" · {mmdd(pr[0])} 출력함" if pr else ""), "→ 같이 보냈는지 확인", "warn")
                todo += 1
            elif ln["kind"] == "conflict":
                e = ("⚠", "아직 배송준비중", f"→ 자체배송(직접전달) 처리 · {ln['place']}", "hold")
                todo += 1
            else:
                continue
            entries.append({"order": ln["order"], "mark": e[0], "text": e[1], "todo": e[2], "tag": e[3]})
            ids.append(ln["order"])
        for oid, o in remaining.items():
            if oid in ids or rkey(o) != key:
                continue
            od = _ymd(o.get("order_date"))
            if box_day and od and od > box_day:
                continue            # 상자가 나간 뒤 들어온 새 주문 → 다음 출고 때 나감
            if any(conflict(so, o) for so in scanned):
                e = ("⚠", "아직 배송준비중", f"→ 같이 보냈으면 자체배송(직접전달) 처리 · {place_name(o)}", "hold")
            else:
                pr = printed.get(oid)
                e = ("⚠", f"아직 배송준비중 · {mmdd(od)} 주문" + (f" · {mmdd(pr[0])} 출력함" if pr else ""),
                     "→ 같이 보냈는지 확인", "warn")
            entries.append({"order": oid, "mark": e[0], "text": e[1], "todo": e[2], "tag": e[3]})
            ids.append(oid)
            todo += 1
        if not todo:
            continue
        name = ((base.get("receivers") or [{}])[0] or {}).get("name") or g[0]["name"]
        scan_lns = [x for x in g if x["role"] == "scan"]
        rows = sorted({r for x in scan_lns for r in (scan or {}).get("waybills", {}).get(x["waybill"], {}).get("rows", [])})
        out.append({"name": name, "entries": entries, "copy": f"{name} / {len(ids)}건 묶음 / " + " / ".join(ids),
                    "rows": rows, "can_hide": bool(rows) and all(x["kind"] in ("shipped", "extra") for x in scan_lns)})
    return out


# ---------------------------------------------------------------- 발송 건수 (바코드스캔에 찍힌 12자리 송장, 같은 송장은 1건)
def ship_count(cfg, d_from, d_to, with_list=False):
    """돌려줌: {'days': {'yyyyMMdd': 건수}, 'total': n, ('items': [{d,w,o,n}], 'missing': 목록 없는 날 수)}"""
    url = ship_url(cfg)
    if not url:
        raise C.SheetError("배송 시트 주소가 없습니다.")
    try:
        return C.sheet_call(url, "shipCount", retries=2, **{"from": f"{d_from:%Y%m%d}", "to": f"{d_to:%Y%m%d}",
                                                            "list": "1" if with_list else "0"})
    except C.SheetError as e:
        if "알 수 없는 요청" in str(e):
            raise C.SheetError("배송 시트 Apps Script가 예전 버전입니다. 새 코드를 붙여넣고 '새 버전'으로 다시 배포해 주세요.")
        raise


def write_ship_list_xlsx(path, res, d_from, d_to):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "발송 송장"
    ws.append([f"발송 송장 목록 {d_from:%Y-%m-%d} ~ {d_to:%Y-%m-%d} · 합계 {res.get('total', 0)}건"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(["찍은 날짜", "송장번호", "주문번호(롯데 상품명 칸)", "받는 분", "카페24 주문"])
    for c in ws[2]:
        c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="E7F5EE")
    for it in sorted(res.get("items", []), key=lambda x: (x["d"], x["w"])):
        d = it["d"]
        ws.append([f"{d[:4]}-{d[4:6]}-{d[6:]}", it["w"], it.get("o", ""), it.get("n", ""),
                   "O" if ORDER_RE.search(str(it.get("o", ""))) else ""])
    if res.get("missing"):
        ws.append([])
        ws.append([f"※ 3개월이 지나 바코드스캔 줄이 지워진 날 {res['missing']}일은 건수만 남아 있어 목록에 없습니다."])
    ws.append([])
    ws.append(["날짜별 건수"])
    for d in sorted(res.get("days", {})):
        ws.append([f"{d[:4]}-{d[4:6]}-{d[6:]}", res["days"][d]])
    for col, w in (("A", 14), ("B", 16), ("C", 34), ("D", 12), ("E", 10)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A3"
    wb.save(path)
    return path
