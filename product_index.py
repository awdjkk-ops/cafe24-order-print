# -*- coding: utf-8 -*-
"""상품 목록 저장 + 상품명 코드로 카페24 상품 찾기 (주문서 사진용)

- 하루 최대 2번(관리 탭에서 시각 지정, 기본 15:40) 카페24 상품 전체의 번호·상품명·판매 여부를 PC에 저장
- 카페24 상품과 연결 안 된 마켓 주문(쿠팡·스마트스토어 등)의 상품명에서 코드를 찾아 카페24 상품을 고름
  ① 맨 앞 코드 'SG326-…'  → 예전 규칙 그대로 (코드 정확히 같음·단종 아님·판매 중·가장 최근, 0 개수만 다른 코드도)
  ② 맨 끝 코드 '… SV227 (1개)'  → 코드가 들어 있는 카페24 상품 중 특징 조각이
     카페24 상품명이 그 코드로 시작하면 1개, 중간에만 있으면 2개 이상 겹침
  ③ 중간 코드 (맨 끝에 코드가 없을 때, 뒤에서부터 최대 2개) → 같은 식으로 3개 / 4개 이상
  - 코드 비교는 대소문자와 '-'를 무시 (CL-100 = CL100)
  - 상품명 비교는 한글을 두 글자 조각으로 잘라서 (띄어쓰기가 달라도: 고정볼커버 ↔ 고정볼가림 커버)
  - 흔한 조각(전체 상품의 2% 넘게 나오는 것: 골드·도금·실버·비즈 등)은 비교에서 뺌
  - 애매하면(동점) 사진 없이 빈칸 → 잘못된 사진보다 빈칸이 안전
- 목록이 없거나 그 코드가 목록에 없으면(오늘 올린 새 상품) 카페24에 바로 물어봄
"""
import datetime as dt
import json
import os
import re
import threading
import time
from pathlib import Path

import order_print as op

LIST_FILE = op.DATA / "product_list.json"
STATE_FILE = op.DATA / "product_list_state.json"
DEFAULT_TIMES = ["15:40", ""]
WINDOW_MIN = 30                      # 지정 시각이 지나고 30분 안에만 받음 (창을 늦게 켜도 켜자마자 받지 않음)
TOKEN_RE = re.compile(r"(?<![A-Za-z0-9])([A-Za-z]{1,6}-?\d{1,6})(?![A-Za-z0-9])")
TAIL_RE = re.compile(r"(?<![A-Za-z0-9])([A-Za-z]{1,6}-?\d{1,6})\s*(?:[\(\[][^\)\]]*[\)\]]\s*)?$")
WORD_RE = re.compile(r"[가-힣A-Za-z][가-힣A-Za-z0-9]+")
ALWAYS_COMMON = {"비즈", "즈메", "메이", "이커", "beadsmaker", "mm", "cm"}     # '비즈메이커' 조각, 단위만
_LOCK = threading.Lock()
_IDX = {"mtime": None, "idx": None}


def norm(code):
    return re.sub(r"[^A-Z0-9]", "", str(code or "").upper())


# ---------------------------------------------------------------- 설정
def settings(cfg):
    cfg = cfg or {}
    times = list(cfg.get("plist_times") or DEFAULT_TIMES) + ["", ""]
    return {"on": bool(cfg.get("plist_on", True)), "times": [t for t in times[:2]]}


def valid_time(t):
    return bool(re.fullmatch(r"([01]?\d|2[0-3]):[0-5]\d", str(t or "").strip()))


# ---------------------------------------------------------------- 목록 받기
def info():
    """{'t': 받은 시각, 'n': 상품 수} 또는 None"""
    try:
        with open(LIST_FILE, encoding="utf-8") as f:
            d = json.load(f)
        return {"t": d.get("t", ""), "n": len(d.get("items", []))}
    except Exception:
        return None


def download(cfg, token=None, progress=None):
    """카페24 상품 전체 (번호, 상품명, 판매, 진열) → product_list.json (다 받은 뒤 한 번에 바꿔 끼움)"""
    if not _LOCK.acquire(blocking=False):
        raise RuntimeError("이미 상품 목록을 받는 중입니다.")
    try:
        token = token or op.get_access_token(cfg)
        items, since, total = [], 0, None
        try:
            total = int(op.api_get(cfg, token, "/admin/products/count", {}).get("count") or 0)
        except Exception:
            pass
        while True:
            data = None
            for k in range(4):                                  # 카페24 일시 오류(500 등)면 잠시 뒤 다시
                try:
                    data = op.api_get(cfg, token, "/admin/products", {
                        "since_product_no": since, "limit": 100,
                        "fields": "product_no,product_name,selling,display"})
                    break
                except op.AuthError:
                    raise
                except Exception as e:
                    if k == 3:
                        raise
                    op.log.warning(f"[상품 목록] 받기 재시도 ({k + 1}): {e}")
                    time.sleep((2, 5, 10)[k])
            prods = data.get("products", [])
            if not prods:
                break
            for p in prods:
                items.append([int(p["product_no"]), str(p.get("product_name") or ""), p.get("selling") == "T",
                              p.get("display") == "T"])
            since = max(int(p["product_no"]) for p in prods)
            if progress:
                progress(len(items), total or len(items))
            if len(prods) < 100:
                break
            time.sleep(0.15)
        if not items:
            raise RuntimeError("카페24에서 상품을 하나도 받지 못했습니다.")
        tmp = Path(str(LIST_FILE) + ".tmp")
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({"t": dt.datetime.now().isoformat(timespec="seconds"), "items": items}, f, ensure_ascii=False)
        os.replace(tmp, LIST_FILE)
        _IDX["mtime"] = None
        op.log.info(f"[상품 목록] 저장: 상품 {len(items)}개")
        return len(items)
    finally:
        _LOCK.release()


def due_slot(cfg, now=None):
    """지금 받아야 하는 시각 칸 ('2026-12-18|15:40') 또는 None"""
    s = settings(cfg)
    if not s["on"]:
        return None
    now = now or dt.datetime.now()
    done = op.read_json(STATE_FILE, {})
    for t in s["times"]:
        if not valid_time(t):
            continue
        h, m = map(int, t.split(":"))
        at = now.replace(hour=h, minute=m, second=0, microsecond=0)
        key = f"{now:%Y-%m-%d}|{h:02d}:{m:02d}"
        if at <= now < at + dt.timedelta(minutes=WINDOW_MIN) and not done.get(key):
            return key
    return None


def mark_slot(key):
    done = op.read_json(STATE_FILE, {})
    today = key.split("|")[0]
    done = {k: v for k, v in done.items() if k.split("|")[0] >= today}    # 오늘 것만 남김
    done[key] = True
    op.write_json(STATE_FILE, done)


# ---------------------------------------------------------------- 찾기
SIZE_RE = re.compile(r"(?<![0-9.])(\d+(?:\.\d+)?(?:\s*[x×*~-]\s*\d+(?:\.\d+)?)*)\s*(mm|cm|m)(?![a-z])", re.I)


def _words(name):
    """비교용 조각: 한글은 두 글자씩(띄어쓰기 무관), 영문 낱말은 통째로, 크기는 '3x5mm'처럼 통째로 (코드처럼 생긴 말·mm 단위만은 뺌)"""
    out = set()
    name = str(name or "")
    for num, unit in SIZE_RE.findall(name):
        out.add(re.sub(r"\s+", "", num).replace("×", "x").replace("*", "x") + unit.lower())
    name = SIZE_RE.sub(" ", name)
    for w in WORD_RE.findall(name):
        if TOKEN_RE.fullmatch(w):
            continue
        for run in re.findall(r"[가-힣]+", w):
            if len(run) == 1:
                continue
            out.update(run[i:i + 2] for i in range(len(run) - 1))
        for en in re.findall(r"[A-Za-z]{2,}", w):
            out.add(en.lower())
    return out


def _load_index():
    try:
        mt = LIST_FILE.stat().st_mtime
    except OSError:
        return None
    if _IDX["idx"] is not None and _IDX["mtime"] == mt:
        return _IDX["idx"]
    try:
        with open(LIST_FILE, encoding="utf-8") as f:
            items = json.load(f).get("items", [])
    except Exception:
        return None
    front, tok, freq = {}, {}, {}
    prods = []
    for no, name, selling, display in items:
        p = {"product_no": no, "product_name": name, "selling": "T" if selling else "F"}
        prods.append(p)
        ws = _words(name)
        for w in ws:
            freq[w] = freq.get(w, 0) + 1
        fc = op.product_code(name)
        if fc:
            front.setdefault(fc, []).append(p)
        for t in set(norm(x) for x in TOKEN_RE.findall(name)):
            tok.setdefault(t, []).append(p)
        if fc:
            tok.setdefault(norm(fc), [])
            if p not in tok[norm(fc)]:
                tok[norm(fc)].append(p)
    limit = max(20, int(len(prods) * 0.02))
    common = {w for w, n in freq.items() if n > limit} | ALWAYS_COMMON
    idx = {"front": front, "tok": tok, "common": common, "n": len(prods)}
    _IDX.update(mtime=mt, idx=idx)
    return idx


def _ok(p):
    return p.get("selling") == "T" and "단종" not in str(p.get("product_name"))


def _feature(name, common):
    return _words(name) - common


def _choose(cands, code_n, order_name, need, common):
    """특징 조각이 기준 이상 겹치는 후보 중: 코드로 시작하는 상품 우선 → 겹침 많은 순. 동점이면 'TIE'
    need = (코드로 시작하는 카페24 상품일 때 기준, 코드가 중간에 있는 카페24 상품일 때 기준)"""
    fw = _feature(order_name, common)
    scored = []
    for p in cands:
        if not _ok(p):
            continue
        ov = len(fw & _feature(p["product_name"], common))
        starts = norm(op.product_code(p["product_name"]) or "") == code_n or \
            norm(str(p["product_name"]).split("-")[0]) == code_n
        if ov < (need[0] if starts else need[1]):
            continue
        scored.append((starts, ov, p))
    if not scored:
        return None, 0
    scored.sort(key=lambda x: (x[0], x[1]), reverse=True)
    if len(scored) > 1 and scored[0][:2] == scored[1][:2]:
        return "TIE", scored[0][1]
    return scored[0][2], scored[0][1]


def code_candidates(order_name):
    """(종류, 코드) 목록 — 맨 앞 → 맨 끝 → 중간(뒤에서부터 최대 2개)"""
    name = str(order_name or "")
    out, seen = [], set()
    fc = op.product_code(name)
    if fc:
        out.append(("front", fc)); seen.add(norm(fc))
    m = TAIL_RE.search(name)
    tail = m.group(1) if m else None
    if tail and norm(tail) not in seen:
        out.append(("tail", tail)); seen.add(norm(tail))
    if not tail:
        mids = [t for t in TOKEN_RE.findall(name) if norm(t) not in seen]
        for t in list(reversed(mids))[:2]:
            out.append(("mid", t)); seen.add(norm(t))
    return out


def _live_cands(cfg, token, code):
    """목록에 없을 때 카페24에 바로 물어봄 (하루 기억)"""
    cache = op.read_json(op.CODE_MAP_FILE, {})
    key = "?" + norm(code)
    e = cache.get(key)
    now = time.time()
    if e and now - e.get("t", 0) < 86400:
        return e.get("cands", [])
    cands = []
    for q in dict.fromkeys([code, norm(code)]):
        try:
            data = op.api_get(cfg, token, "/admin/products", {
                "product_name": q, "fields": "product_no,product_name,selling,display", "limit": 100})
        except op.AuthError:
            raise
        except Exception as ex:
            op.log.warning(f"[사진] 코드 {code} 바로 찾기 실패: {ex}")
            return []
        for p in data.get("products", []):
            toks = {norm(x) for x in TOKEN_RE.findall(str(p.get("product_name")))} | \
                {norm(op.product_code(p.get("product_name")) or "")}
            if norm(code) in toks and all(c["product_no"] != p["product_no"] for c in cands):
                cands.append({"product_no": p["product_no"], "product_name": p.get("product_name"),
                              "selling": p.get("selling")})
        time.sleep(0.2)
    cache[key] = {"cands": cands, "t": now}
    op.write_json(op.CODE_MAP_FILE, cache)
    return cands


def find_extra(cfg, token, order_name):
    """맨 앞 코드 규칙으로 못 찾은 상품명 → (카페24 상품번호, 설명) 또는 (None, 이유)"""
    idx = _load_index()
    common = idx["common"] if idx else ALWAYS_COMMON
    for kind, code in code_candidates(order_name):
        # 카페24 상품명이 그 코드로 '시작'하면 이미 강한 표시라 기준을 낮게, 중간에만 있으면 높게
        need = (3, 4) if kind == "mid" else (1, 2)
        cn = norm(code)
        cands = list(idx["tok"].get(cn, [])) if idx else []
        src = "목록"
        if not cands:
            cands, src = _live_cands(cfg, token, code), "바로 찾기"
        if not cands:
            continue
        p, ov = _choose(cands, cn, order_name, need, common)
        label = {"front": "앞", "tail": "뒤쪽", "mid": "중간"}[kind]
        if p == "TIE":
            op.log.info(f"[사진] 상품명 {label} 코드 {code}: 맞는 카페24 상품이 여러 개라 사진 안 넣음 ({str(order_name)[:40]})")
            return None, "tie"
        if p:
            op.log.info(f"[사진] 상품명 {label} 코드 {code} → 카페24 상품 {p['product_no']} "
                        f"({str(p['product_name'])[:30]}) · 겹친 조각 {ov} · {src}")
            return str(p["product_no"]), ""
        op.log.info(f"[사진] 상품명 {label} 코드 {code}: 코드는 있지만 상품명이 달라 사진 안 넣음 ({str(order_name)[:40]})")
    return None, "none"


def front_from_list(code):
    """맨 앞 코드: 저장 목록에서 예전 규칙 그대로 (없으면 None → 예전처럼 카페24에 물어봄)"""
    idx = _load_index()
    if not idx:
        return None
    for q in [code] + op._zero_variants(code):
        p = op._pick_product(idx["front"].get(q, []), q)
        if p:
            return str(p["product_no"])
    return None
