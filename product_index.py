# -*- coding: utf-8 -*-
"""상품 목록 저장 + 상품명·옵션 코드로 카페24 상품 찾기 (주문서 사진용)

- 하루 최대 2번(관리 탭에서 시각 지정, 기본 15:40) 카페24 상품 전체의 번호·상품명·판매 여부를 PC에 저장
- 카페24 상품과 연결 안 된 마켓 주문(쿠팡·스마트스토어 등)의 사진을 코드로 찾음. 순서:
  ⓪ 옵션 속 코드 (괄호 안 → 옵션 맨 끝 → 그 밖, 최대 2개) — 여러 상품을 옵션으로 묶은 상품용
  ① 상품명 맨 앞 코드 'SG326-…' → 예전 규칙 그대로 (order_print.fetch_images)
  ② 상품명 맨 끝 코드 '… SV227 (1개)'
  ③ 상품명 중간 코드 (맨 끝에 코드가 없을 때, 뒤에서부터 최대 2개)
- 코드는 '카페24 상품 목록에 실제로 있는 코드'만 인정 (글자 수 제한 없음: SV501, S-151, B-17, X-12, CL-100 …)
  · 비교할 때 대소문자와 '-'는 무시, 숫자는 전부 같아야 함 (S-15 ≠ S-151)
  · 카페24 상품명이 그 코드로 시작('SG326-…', 'S-151 시드비즈…')하는지에 따라 기준이 다름
- 안전장치: 판매 중·단종 아님 + 상품명(+옵션)과 카페24 상품명의 조각 비교 (한글 두 글자 조각·크기·영문 낱말)
  · 코드로 시작 + 모양이 분명한 코드(영문 2글자 이상, 또는 '-' 있음): 조각 1개 이상 (흔한 말 포함)
  · 코드로 시작 + 영문 1글자 '-' 없음(S151·S925 등): 흔한 말 뺀 특징 조각 3개 이상
  · 코드가 카페24 상품명 중간에만 있음: 특징 조각 2개 이상
  · 상품명 중간 코드(③)는 각 기준 +1~2 더 엄격
  · 흔한 말 = 전체 상품의 2% 넘게 나오는 조각 (+ 비즈메이커, mm). 애매하면(동점) 빈칸 — 잘못된 사진보다 안전
- 목록이 없거나 목록에 없는 코드(오늘 올린 새 상품)는 카페24에 바로 물어봄 (모양이 분명한 코드만, 상품당 최대 2개, 하루 기억)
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
        for t in set(norm(x) for x in TOKEN_RE.findall(name)) | ({norm(fc)} if fc else set()):
            tok.setdefault(t, []).append(p)
    limit = max(20, int(len(prods) * 0.02))
    common = {w for w, n in freq.items() if n > limit} | ALWAYS_COMMON
    idx = {"front": front, "tok": tok, "common": common, "n": len(prods)}
    _IDX.update(mtime=mt, idx=idx)
    return idx


LEAD_RE = re.compile(r"^\s*([A-Za-z]{1,6}-?\d{1,6})(?=[\s\-_(\[]|$)")


def lead(name):
    """카페24 상품명의 맨 앞 코드: 'SG326-…' → SG326, 'S-151 시드비즈…' → S-151, 'CL-100-…' → CL-100"""
    fc = op.product_code(name)
    m = LEAD_RE.match(str(name or ""))
    if m and (not fc or len(norm(m.group(1))) > len(norm(fc))):
        return m.group(1)
    return fc


def strong(code):
    """모양이 분명한 코드: 영문 2글자 이상, 또는 '-'가 있음 (S925·A1·M10 같은 표기와 구분)"""
    c = str(code or "")
    return "-" in c or len(re.match(r"[A-Za-z]*", c).group(0)) >= 2


def _ok(p):
    return p.get("selling") == "T" and "단종" not in str(p.get("product_name"))


def _feature(name, common):
    return _words(name) - common


def _choose(cands, code, text, kind, common):
    """기준을 넘는 후보 중: 코드로 시작하는 상품 우선 → 특징 조각 많은 순 → 전체 조각 많은 순. 동점이면 'TIE'"""
    cn = norm(code)
    allw = _words(text) - ALWAYS_COMMON
    feat = allw - common
    extra = 1 if kind == "mid" else 0
    scored = []
    for p in cands:
        if not _ok(p):
            continue
        pw = _words(p["product_name"]) - ALWAYS_COMMON
        ov_all, ov_feat = len(allw & pw), len(feat & (pw - common))
        starts = norm(lead(p["product_name"]) or "") == cn
        if starts and strong(code):
            ok = ov_all >= 1 + extra if not extra else ov_feat >= 2
        elif starts:                                     # S925·A1처럼 표기와 헷갈리는 모양 → 더 엄격
            ok = ov_feat >= 3 + extra
        else:
            ok = ov_feat >= 2 + 2 * extra
        if ok:
            scored.append((starts, ov_feat, ov_all, p))
    if not scored:
        return None, 0
    scored.sort(key=lambda x: x[:3], reverse=True)
    if len(scored) > 1 and scored[0][:3] == scored[1][:3]:
        return "TIE", scored[0][1]
    return scored[0][3], scored[0][1]


PAREN_RE = re.compile(r"[\(\[]\s*([A-Za-z]{1,6}-?\d{1,6})\s*[\)\]]")


def option_candidates(option):
    """옵션 속 코드: 괄호 안 → 옵션 맨 끝 → 그 밖 (최대 2개)"""
    opt = str(option or "")
    out, seen = [], set()

    def add(c):
        if c and norm(c) not in seen and len(out) < 2:
            out.append(("option", c)); seen.add(norm(c))
    for c in PAREN_RE.findall(opt):
        add(c)
    for part in re.split(r",|/", opt):
        m = TAIL_RE.search(part.strip())
        if m:
            add(m.group(1))
    for c in reversed(TOKEN_RE.findall(opt)):
        add(c)
    return out


def code_candidates(order_name):
    """상품명 속 코드 (종류, 코드) — 맨 앞 → 맨 끝 → 중간(뒤에서부터 최대 2개)"""
    name = str(order_name or "")
    out, seen = [], set()
    fc = lead(name)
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
                {norm(lead(p.get("product_name")) or "")}
            if norm(code) in toks and all(c["product_no"] != p["product_no"] for c in cands):
                cands.append({"product_no": p["product_no"], "product_name": p.get("product_name"),
                              "selling": p.get("selling")})
        time.sleep(0.2)
    cache[key] = {"cands": cands, "t": now}
    op.write_json(op.CODE_MAP_FILE, cache)
    return cands


LABEL = {"option": "옵션", "front": "앞", "tail": "뒤쪽", "mid": "중간"}


def find_extra(cfg, token, order_name, option="", stage="all"):
    """코드로 카페24 상품 찾기 → (상품번호, '') 또는 (None, 이유)
    stage: 'option' 옵션 코드만 / 'name' 상품명 코드만 / 'all' 둘 다 (옵션 먼저)"""
    idx = _load_index()
    common = idx["common"] if idx else set()
    text = f"{order_name} {option}"
    cands_list = []
    if stage in ("option", "all"):
        cands_list += option_candidates(option)
    if stage in ("name", "all"):
        cands_list += code_candidates(order_name)
    asked = 0
    for kind, code in cands_list:
        cn = norm(code)
        cands = list(idx["tok"].get(cn, [])) if idx else []
        src = "목록"
        if not cands:
            if not strong(code) or asked >= 2:            # 바로 물어보기는 모양이 분명한 코드만, 최대 2개
                continue
            asked += 1
            cands, src = _live_cands(cfg, token, code), "바로 찾기"
        if not cands:
            continue                                     # 카페24에 없는 코드 → 코드가 아님
        p, ov = _choose(cands, code, text, kind, common)
        what = f"[사진] {LABEL[kind]} 코드 {code}"
        if p == "TIE":
            op.log.info(f"{what}: 맞는 카페24 상품이 여러 개라 사진 안 넣음 ({str(order_name)[:40]})")
            return None, "tie"
        if p:
            op.log.info(f"{what} → 카페24 상품 {p['product_no']} ({str(p['product_name'])[:30]}) · 겹친 특징 {ov} · {src}")
            return str(p["product_no"]), ""
        op.log.info(f"{what}: 코드는 있지만 상품명이 달라 사진 안 넣음 ({str(order_name)[:40]})")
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
