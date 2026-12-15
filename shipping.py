# -*- coding: utf-8 -*-
"""배송 처리 (배송 탭)
- 배송 시트(구글): '롯데택배' 탭 = 롯데 엑셀(운송장번호 ↔ 상품명 칸의 카페24 주문번호),
                   '바코드스캔' 탭 = A칸 스캔, B칸 처리 결과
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
        e = lotte.setdefault(w, {"orders": [], "name": "", "addr": "", "date": "", "other": False})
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


def plan(scan, orders):
    """표에 보일 줄 목록 (송장 순서 = 처음 찍힌 순서). 한 주문은 처음 찍힌 송장 하나로만 처리.
    줄: {waybill, order, name, items(배송할 품목코드), status, note, kind, check, rows, bundle(n/m), extra_wb}"""
    lines, owner = [], {}
    wbs = sorted(scan["waybills"].items(), key=lambda kv: kv[1]["first"])
    for w, info in wbs:
        for o in info["orders"]:
            owner.setdefault(o, w)
    for w, info in wbs:
        n_orders = len(info["orders"])
        for k, oid in enumerate(info["orders"], 1):
            ln = {"waybill": w, "order": oid, "name": info["name"], "items": [], "status": "", "note": "",
                  "kind": "ok", "check": False, "rows": info["rows"], "bundle": (k, n_orders) if n_orders > 1 else None,
                  "excel": info["excel"], "extra_wb": []}
            if owner[oid] != w:
                ln.update(kind="extra", status="-", note=f"추가 상자 (주문은 송장 {owner[oid]}로 처리)")
                lines.append(ln)
                continue
            o = orders.get(oid)
            if not o:
                ln.update(kind="err", status="찾을 수 없음", note="카페24에서 주문을 찾지 못함")
                lines.append(ln)
                continue
            rcv = (o.get("receivers") or [{}])[0] or {}
            ln["name"] = rcv.get("name") or ln["name"]
            items = o.get("items") or []
            sts = [str(i.get("order_status") or "") for i in items]
            ok_items = [i.get("order_item_code") for i in items if str(i.get("order_status")) in SHIP_OK]
            claim = [s for s in sts if s[:1] in ("C", "R", "E") and s not in ("C40", "C41", "C47", "C48", "C49")]
            names = sorted(set(st_name(s) for s in sts)) or ["-"]
            ln["status"] = " · ".join(names)
            ln["items"] = ok_items
            if ok_items:
                ln["kind"], ln["check"] = "ok", True
                left = len(items) - len(ok_items)
                notes = []
                if claim:
                    ln["kind"] = "claim"
                    notes.append(f"{'·'.join(sorted(set(st_name(s) for s in claim)))} 있음 — 확인 필요")
                if left and not claim:
                    notes.append(f"배송준비중 아닌 품목 {left}개는 빠짐")
                if ln["excel"]:
                    notes.append("엑셀 만들었지만 아직 배송준비중 (업로드 확인)")
                ln["note"] = " / ".join(notes)
            elif all(s in SHIPPED for s in sts if not s.startswith("C4")) and any(s in SHIPPED for s in sts):
                ln.update(kind="shipped", note="이미 배송됨 (건너뜀)")
            elif claim:
                ln.update(kind="claim", note=f"{'·'.join(sorted(set(st_name(s) for s in claim)))} — 배송할 품목 없음")
            elif o.get("canceled") == "T" or (sts and all(s.startswith("C4") for s in sts)):
                ln.update(kind="shipped", note="취소된 주문 (건너뜀)")
            else:
                ln.update(kind="wait", note="배송준비중 품목 없음 (건너뜀)")
            lines.append(ln)
    # 묶음 후보: 같은 받는 분의 안 찍힌 송장 주문 중 카페24 받는 분·주소가 완전히 같고 배송준비중인 것
    cand = bundle_candidates(scan)
    used = {ln["order"] for ln in lines}
    out = []
    for ln in lines:
        out.append(ln)
        if ln["kind"] in ("extra", "err") or ln is not next(x for x in lines if x["waybill"] == ln["waybill"]):
            continue
        base = orders.get(ln["order"])
        if not base:
            continue
        brcv = (base.get("receivers") or [{}])[0] or {}
        for oid, w2 in cand.get(ln["waybill"], []):
            o = orders.get(oid)
            if not o or oid in used:
                continue
            rcv = (o.get("receivers") or [{}])[0] or {}
            if (_k(rcv.get("name")), _k(rcv.get("address_full"))) != (_k(brcv.get("name")), _k(brcv.get("address_full"))):
                continue
            ok_items = [i.get("order_item_code") for i in o.get("items") or [] if str(i.get("order_status")) in SHIP_OK]
            if not ok_items:
                continue
            used.add(oid)
            out.append({"waybill": ln["waybill"], "order": oid, "name": rcv.get("name") or "", "items": ok_items,
                        "status": " · ".join(sorted(set(st_name(i.get("order_status")) for i in o.get("items") or []))),
                        "note": f"묶음 후보 — 같은 받는 분, 송장 {w2}는 안 찍힘. 같은 상자로 나가면 체크",
                        "kind": "bundle", "check": True, "rows": ln["rows"], "bundle": None, "excel": False,
                        "extra_wb": [], "own_wb": w2})
    lines = out
    # 같은 주문이 다른 송장에도 찍혔으면 표시
    for ln in lines:
        if ln["kind"] != "extra":
            ln["extra_wb"] = [x["waybill"] for x in lines if x["order"] == ln["order"] and x["kind"] == "extra"]
            if ln["extra_wb"]:
                ln["note"] = (ln["note"] + " / " if ln["note"] else "") + f"추가 상자 {len(ln['extra_wb'])}개"
    return lines


def selected(lines):
    return [ln for ln in lines if ln["check"] and ln["items"]]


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


def rows_to_mark(scan, lines, done_orders):
    """시트 B칸에 적을 줄. 돌려줌: (이번에 처리한 송장 줄, 이미 배송돼 끝난 송장 줄)
    - 송장의 주문이 모두 이번 처리·이미 배송·추가 상자·묶음 후보면 그 송장 줄 전부
    - 이번 처리 없이 모두 이미 배송된 송장은 '배송 확인'으로 (엑셀만 만들었던 줄이 계속 나오지 않게)"""
    by_wb = {}
    for ln in lines:
        by_wb.setdefault(ln["waybill"], []).append(ln)
    now, old = [], []
    for w, lns in by_wb.items():
        if w not in scan["waybills"]:
            continue
        if not all(ln["order"] in done_orders or ln["kind"] in ("shipped", "extra", "bundle") for ln in lns):
            continue
        if any(ln["order"] in done_orders for ln in lns):
            now.extend(scan["waybills"][w]["rows"])
        else:
            old.extend(scan["waybills"][w]["rows"])
    return now, old


def stamp(text):
    return f"{text} {dt.datetime.now():%m/%d %H:%M} {pc_name()}"


def order_ids(scan):
    """카페24에서 확인할 주문: 찍힌 송장의 주문 + 묶음 후보 주문"""
    ids = [o for _, i in sorted(scan["waybills"].items(), key=lambda kv: kv[1]["first"]) for o in i["orders"]]
    for lst in bundle_candidates(scan).values():
        ids += [o for o, _ in lst]
    return list(dict.fromkeys(ids))
