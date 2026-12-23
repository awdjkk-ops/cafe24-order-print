# -*- coding: utf-8 -*-
"""통합 창 - '배송' 탭: 바코드로 찍은 송장 → 카페24 배송 처리 (일괄배송 엑셀 / 바로 처리)"""
import os
import time
import tkinter as tk
from tkinter import ttk, messagebox

import courier as C
import order_print as op
import shipping as S
import theme as T
from gui_schedule import hint


def copy_text_cells(widget, rows):
    """표(줄×칸)를 복사. 윈도우에서는 엑셀용 HTML도 같이 넣어 긴 숫자가 텍스트로 붙도록 (7.67E+14·끝자리 0 방지)
    돌려줌: True = 텍스트 표시까지 넣음, False = 일반 글자로만 복사"""
    plain = "\r\n".join("\t".join(str(c) for c in r) for r in rows)
    if os.name == "nt":
        try:
            _win_clip(plain, rows)
            return True
        except Exception as e:
            op.log.warning(f"[복사] 엑셀용 복사 실패, 글자로만 복사: {e}")
    widget.clipboard_clear(); widget.clipboard_append(plain); widget.update()
    return False


def _win_clip(plain, rows):
    import ctypes
    from ctypes import wintypes
    from html import escape
    u32, k32 = ctypes.windll.user32, ctypes.windll.kernel32
    u32.OpenClipboard.argtypes = [wintypes.HWND]
    u32.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]
    u32.SetClipboardData.restype = wintypes.HANDLE
    u32.RegisterClipboardFormatW.argtypes = [wintypes.LPCWSTR]
    k32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
    k32.GlobalAlloc.restype = wintypes.HGLOBAL
    k32.GlobalLock.argtypes = [wintypes.HGLOBAL]
    k32.GlobalLock.restype = ctypes.c_void_p
    k32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
    td = "<td style='mso-number-format:\"\\@\"'>"
    table = "<table>" + "".join("<tr>" + "".join(f"{td}{escape(str(c))}</td>" for c in r) + "</tr>" for r in rows) + "</table>"
    pre = "<html><head><meta charset='utf-8'></head><body><!--StartFragment-->"
    post = "<!--EndFragment--></body></html>"
    head = "Version:0.9\r\nStartHTML:{:010d}\r\nEndHTML:{:010d}\r\nStartFragment:{:010d}\r\nEndFragment:{:010d}\r\n"
    hlen = len(head.format(0, 0, 0, 0).encode())
    body = (pre + table + post).encode("utf-8")
    sf = hlen + len(pre.encode()); ef = sf + len(table.encode())
    html = head.format(hlen, hlen + len(body), sf, ef).encode() + body

    def put(fmt, data):
        h = k32.GlobalAlloc(0x0002, len(data))
        ptr = k32.GlobalLock(h)
        ctypes.memmove(ptr, data, len(data))
        k32.GlobalUnlock(h)
        if not u32.SetClipboardData(fmt, h):
            raise OSError("SetClipboardData 실패")
    for _ in range(10):
        if u32.OpenClipboard(None):
            break
        import time as _t; _t.sleep(0.05)
    else:
        raise OSError("클립보드를 열 수 없음")
    try:
        u32.EmptyClipboard()
        put(13, (plain + "\0").encode("utf-16-le"))                       # CF_UNICODETEXT
        put(u32.RegisterClipboardFormatW("HTML Format"), html + b"\0")
    finally:
        u32.CloseClipboard()

COLS = [("wb", "송장번호", 115), ("order", "주문번호", 150), ("name", "받는 분", 80),
        ("status", "카페24 상태", 130), ("items", "품목", 44), ("note", "비고", 420)]
KIND_TAG = {"claim": "red", "err": "red", "shipped": "gray", "extra": "gray", "wait": "gray", "bundle": "yellow",
            "nowb": "orange", "conflict": "purple", "done": "done"}
YELLOW, ORANGE, PURPLE = "#FFF6CC", "#FAEEDA", "#EEEDFE"
BROWN, PURPLE_INK = "#633806", "#3C3489"


class ShipTab(ttk.Frame):
    def __init__(self, master, app):
        super().__init__(master, padding=12, style="Page.TFrame")
        self.app = app
        self.scan = None
        self.lines = []
        self.columnconfigure(0, weight=1)

        # ── 롯데 엑셀 올리기 (끌어다 놓기 / 파일 고르기)
        drop = tk.Frame(self, bg=T.CARD, highlightthickness=2, highlightbackground="#B9C3BE", cursor="hand2")
        drop.grid(row=0, column=0, sticky="we", pady=(0, 8))
        self.drop_lb = tk.Label(drop, text="롯데택배 엑셀을 여기로 끌어다 놓으세요  (또는 이곳을 눌러 파일 고르기)",
                                bg=T.CARD, fg=T.INK, font=T.f(11, True), pady=8, cursor="hand2")
        self.drop_lb.pack(fill="x")
        self.drop_sub = tk.Label(drop, text="", bg=T.CARD, fg="#666666", font=T.f(9), pady=0)
        self.drop_sub.pack(fill="x", pady=(0, 6))
        for w in (drop, self.drop_lb, self.drop_sub):
            w.bind("<Button-1>", lambda e: self.pick_lotte())
        self.drop = drop
        self._enable_dnd([drop, self.drop_lb, self.drop_sub])
        self._show_last_upload()

        r1 = ttk.Frame(self, style="Page.TFrame"); r1.grid(row=1, column=0, sticky="we")
        r1.columnconfigure(0, weight=1)
        top = ttk.LabelFrame(r1, text=" 배송 처리 (바코드로 찍은 송장 → 카페24) ", padding=10)
        top.grid(row=0, column=0, sticky="nswe")
        self._count_box(r1)
        hint(top, "배송 시트의 '롯데택배' 탭(위 칸에 끌어다 놓거나 직접 붙여넣기)과 '바코드스캔' 탭(A칸에 찍은 송장)을 읽어, "
                  "찍힌 상자의 카페24 주문 중 '배송준비중' 품목만 배송 처리합니다. 처리가 끝난 스캔 줄은 '처리결과' 칸(VLOOKUP 칸 오른쪽)에 결과가 적혀 "
                  "다음부터 나오지 않습니다. 두 PC에서 함께 써도 이미 배송된 주문은 건너뜁니다.",
             row=0, column=0, columnspan=6, sticky="w", pady=(0, 8), wrap=560)
        ttk.Label(top, text="롯데 자료 읽을 기간: 최근").grid(row=1, column=0, sticky="w")
        self.days = tk.StringVar(value=str((app.cfg or {}).get("ship_days", 5)))
        sp = ttk.Spinbox(top, from_=5, to=30, increment=1, width=4, textvariable=self.days, state="readonly",
                         command=self._save_days)
        sp.grid(row=1, column=1, sticky="w", padx=(4, 2))
        ttk.Label(top, text="일 (5~30일, 오래된 상자를 찍었으면 늘려 주세요)").grid(row=1, column=2, sticky="w")
        ttk.Button(top, text="바코드 스캔 불러오기", style="Accent.TButton", command=self.load).grid(
            row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))
        self.url_lb = ttk.Label(top, text="", style="Hint.TLabel")
        self.url_lb.grid(row=2, column=2, columnspan=3, sticky="w", padx=(10, 0), pady=(8, 0))

        self.sum_lb = ttk.Label(self, text="[바코드 스캔 불러오기]를 누르세요.", style="PageTitle.TLabel")
        self.sum_lb.grid(row=2, column=0, sticky="w", pady=(12, 2))
        self.sub_lb = ttk.Label(self, text="", style="PageHint.TLabel", wraplength=1000, justify="left")
        self.sub_lb.grid(row=3, column=0, sticky="w")

        self.banner = tk.Label(self, text="", bg=YELLOW, fg=BROWN, anchor="w", padx=10, pady=6, cursor="hand2",
                               font=T.f(10, True))
        self.banner.bind("<Button-1>", lambda e: self.open_review())

        # ── 체크 버튼 줄 (표 바로 위)
        cf = ttk.Frame(self, style="Page.TFrame"); cf.grid(row=5, column=0, sticky="we", pady=(8, 0))
        ttk.Button(cf, text="모두 체크", command=lambda: self._set_all(True), style="Page.TButton").pack(side="left")
        ttk.Button(cf, text="모두 해제", command=lambda: self._set_all(False), style="Page.TButton").pack(side="left", padx=6)
        self.sel_lb = ttk.Label(cf, text="", style="PageHint.TLabel"); self.sel_lb.pack(side="left", padx=(8, 0))
        ttk.Label(cf, text="표 맨 위 체크 상자를 눌러도 모두 체크/해제 · 이미 엑셀로 내보낸 주문(✔)·자체배송(⊘)은 제외",
                  style="PageHint.TLabel").pack(side="right")

        # ── 표 + 묶음배송 확인 칸
        body = ttk.Frame(self, style="Page.TFrame"); body.grid(row=6, column=0, sticky="nsew", pady=(4, 0))
        lf = ttk.Frame(body, width=700, height=430); lf.grid(row=0, column=0, sticky="nsew")
        lf.grid_propagate(False)
        lf.columnconfigure(0, weight=1); lf.rowconfigure(0, weight=1)
        self._make_check_images()
        st = ttk.Style(self)
        st.configure("Ship.Treeview", rowheight=28)
        self.tree = ttk.Treeview(lf, columns=[c[0] for c in COLS], show="tree headings", selectmode="extended",
                                 style="Ship.Treeview")
        self.tree.column("#0", width=44, minwidth=44, stretch=False, anchor="center")
        self.tree.heading("#0", image=self.img["off"], command=self._toggle_all_head)
        for k, t, w in COLS:
            self.tree.heading(k, text=t)
            self.tree.column(k, width=w, minwidth=30, stretch=False, anchor="center" if k == "items" else "w")
        self.tree.tag_configure("red", foreground=T.RED)
        self.tree.tag_configure("gray", foreground="#9A9A9A")
        self.tree.tag_configure("yellow", background=YELLOW, foreground=BROWN)
        self.tree.tag_configure("orange", background=ORANGE, foreground=BROWN)
        self.tree.tag_configure("purple", background=PURPLE, foreground=PURPLE_INK)
        self.tree.tag_configure("done", foreground="#1B7F3B", background=T.HILITE)
        self.tree.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(lf, orient="vertical", command=self.tree.yview); sb.grid(row=0, column=1, sticky="ns")
        hsb = ttk.Scrollbar(lf, orient="horizontal", command=self.tree.xview); hsb.grid(row=1, column=0, sticky="we")
        self.tree.configure(yscrollcommand=sb.set, xscrollcommand=hsb.set)
        self.tree.bind("<Button-1>", self._click)
        self.tree.bind("<space>", lambda e: self._toggle(self.tree.selection()))
        self.tree.bind("<Button-3>", self._menu)
        self.tree.bind("<Shift-MouseWheel>", lambda e: self.tree.xview_scroll(-1 if e.delta > 0 else 1, "units"))

        bp = ttk.LabelFrame(body, text=" 묶음배송 확인 ", padding=8, width=330, height=430)
        bp.grid(row=0, column=1, sticky="nsew", padx=(10, 0)); bp.grid_propagate(False)
        bp.columnconfigure(0, weight=1); bp.rowconfigure(1, weight=1)
        ttk.Label(bp, text="찍힌 상자 고객 중 같이 보냈어야 할 주문이 남은 고객 (할 일 있는 경우만 · 우클릭 → 확인함)", style="Hint.TLabel",
                  wraplength=300).grid(row=0, column=0, columnspan=2, sticky="w")
        self.bt = T.text_box(tk.Text(bp, width=20, height=10, wrap="word", font=T.f(10)))
        self.bt.grid(row=1, column=0, sticky="nsew", pady=(4, 4))
        bsb = ttk.Scrollbar(bp, orient="vertical", command=self.bt.yview); bsb.grid(row=1, column=1, sticky="ns", pady=(4, 4))
        self.bt.configure(yscrollcommand=bsb.set, state="disabled")
        self.bt.tag_configure("name", font=T.f(10, True), spacing1=6)
        self.bt.tag_configure("ok", foreground="#1B7F3B")
        self.bt.tag_configure("warn", foreground="#993C1D")
        self.bt.tag_configure("hold", foreground=PURPLE_INK)
        self.bt.tag_configure("dim", foreground="#777777")
        self.bt.tag_configure("todo", foreground="#B3261E", lmargin1=34, lmargin2=34)
        self.bt.bind("<Button-3>", self._bundle_menu)
        ttk.Button(bp, text="복사", command=self._copy_bundle).grid(row=2, column=0, sticky="w")
        self.bundle_copy = ""

        bf = ttk.Frame(self, style="Page.TFrame"); bf.grid(row=7, column=0, sticky="we", pady=(8, 0))
        ttk.Button(bf, text="찍힌 번호 문제 보기", command=self.show_problems, style="Page.TButton").pack(side="left")
        ttk.Button(bf, text="카페24에 바로 배송 처리", command=self.ship_direct, style="Page.TButton").pack(side="right")
        ttk.Button(bf, text="카페24 일괄배송 엑셀 만들기", style="Page.Accent.TButton", command=self.make_csv).pack(
            side="right", padx=6)
        hint(self, "체크 상자를 누르면 이번에 보낼지 정합니다. 노란 줄 = 묶음 후보(같은 받는 분, 송장이 안 찍힌 주문 · 기본 체크), "
                   "주황 줄 = 송장 없는 같은 받는 분 주문(늦게 들어와 같이 넣었을 수 있음 · 기본 해제), 보라 줄 = 네이버페이↔스마트스토어라 "
                   "같은 송장 불가(엑셀에서 빠짐 → 카페24에서 자체배송), 빨간 줄 = 취소·반품 신청, 회색 = 이미 배송됨·추가 상자 등 건너뜀. "
                   "한 주문이 상자 여러 개면 처음 찍힌 송장 하나로 주문 전체를 처리합니다. 엑셀 파일은 '택배발송 파일' 폴더에 "
                   "'일괄배송_날짜_시간.csv'로 저장되며, 카페24 배송준비중 관리 → [송장번호 일괄받기]에서 올리면 됩니다.",
             row=8, column=0, sticky="w", pady=(8, 0), wrap=1000, page=True)
        self.refresh()
        self.bundle = []
        self._fill_bundle()

    # ---------------------------------------------------------------- 발송 건수
    def _count_box(self, parent):
        import datetime as _dt
        f = ttk.LabelFrame(parent, text=" 발송 건수 (바코드스캔에 찍힌 상자) ", padding=8)
        f.grid(row=0, column=1, sticky="nse", padx=(10, 0))
        today = _dt.date.today()
        self.c_from = ttk.Entry(f, width=11); self.c_from.grid(row=0, column=0, sticky="w")
        ttk.Label(f, text="~").grid(row=0, column=1, padx=3)
        self.c_to = ttk.Entry(f, width=11); self.c_to.grid(row=0, column=2, sticky="w")
        self.c_from.insert(0, f"{today.replace(day=1):%Y-%m-%d}"); self.c_to.insert(0, f"{today:%Y-%m-%d}")
        ttk.Button(f, text="조회", command=self.count_query).grid(row=0, column=3, padx=(6, 0))
        qf = ttk.Frame(f); qf.grid(row=1, column=0, columnspan=4, sticky="w", pady=(6, 0))
        for t, k in (("오늘", "today"), ("이번 달", "month"), ("지난달", "prev")):
            ttk.Button(qf, text=t, style="Ghost.TButton", command=lambda k=k: self.count_quick(k)).pack(side="left", padx=(0, 4))
        ttk.Button(qf, text="엑셀로 받기", style="Ghost.TButton", command=self.count_export).pack(side="left", padx=(8, 0))
        self.c_total = ttk.Label(f, text="[조회]를 누르세요", font=T.f(12, True))
        self.c_total.grid(row=2, column=0, columnspan=4, sticky="w", pady=(6, 0))
        self.c_days = ttk.Label(f, text="", style="Hint.TLabel", wraplength=300, justify="left")
        self.c_days.grid(row=3, column=0, columnspan=4, sticky="w")

    def _count_range(self):
        import datetime as _dt
        try:
            a = _dt.datetime.strptime(self.c_from.get().strip(), "%Y-%m-%d").date()
            b = _dt.datetime.strptime(self.c_to.get().strip(), "%Y-%m-%d").date()
        except ValueError:
            messagebox.showwarning("발송 건수", "날짜는 2026-12-01처럼 적어 주세요.")
            return None
        if b < a:
            a, b = b, a
        return a, b

    def count_quick(self, k):
        import datetime as _dt
        t = _dt.date.today()
        if k == "today":
            a, b = t, t
        elif k == "month":
            a, b = t.replace(day=1), t
        else:
            b = t.replace(day=1) - _dt.timedelta(days=1)
            a = b.replace(day=1)
        for w, v in ((self.c_from, a), (self.c_to, b)):
            w.delete(0, "end"); w.insert(0, f"{v:%Y-%m-%d}")
        self.count_query()

    def count_query(self, quiet=False):
        rg = self._count_range()
        if not rg or not S.ship_url(self.app.cfg):
            return
        a, b = rg
        cfg = self.app.cfg

        def done(res):
            days = res.get("days", {})
            n_days = (b - a).days + 1
            total = int(res.get("total", 0))
            self.c_total.configure(text=f"합계 {total:,}건" + (f"  (하루 평균 {total / n_days:.0f}건)" if n_days > 1 else ""))
            parts = [f"{d[4:6]}/{d[6:]} {days[d]}" for d in sorted(days, reverse=True)[:14]]
            more = len(days) - 14
            self.c_days.configure(text=" · ".join(parts) + (f" … 외 {more}일" if more > 0 else "") if parts else "찍힌 상자 없음")

        def fail(e):
            if not quiet:
                messagebox.showwarning("발송 건수", f"건수를 가져오지 못했습니다.\n\n{e}")

        def work():
            try:
                return ("ok", S.ship_count(cfg, a, b))
            except Exception as e:
                return ("err", e)
        self.app.bg(work, lambda r: done(r[1]) if r[0] == "ok" else fail(r[1]), "발송 건수 세는 중...", busy=not quiet)

    def count_export(self):
        from tkinter import filedialog
        rg = self._count_range()
        if not rg:
            return
        a, b = rg
        S.OUT_DIR.mkdir(parents=True, exist_ok=True)
        path = filedialog.asksaveasfilename(title="발송 송장 목록 저장", defaultextension=".xlsx",
                                            initialdir=str(S.OUT_DIR),
                                            initialfile=f"발송송장_{a:%Y%m%d}-{b:%Y%m%d}.xlsx",
                                            filetypes=[("엑셀 파일", "*.xlsx")])
        if not path:
            return
        cfg = self.app.cfg

        def done(res):
            try:
                S.write_ship_list_xlsx(path, res, a, b)
            except Exception as e:
                messagebox.showerror("엑셀로 받기", f"저장하지 못했습니다 (파일이 열려 있으면 닫아 주세요).\n\n{e}")
                return
            msg = f"저장했습니다: {os.path.basename(path)}\n합계 {res.get('total', 0)}건"
            if res.get("missing"):
                msg += f"\n\n※ 3개월이 지나 지워진 날 {res['missing']}일은 건수만 있고 목록에는 없습니다."
            messagebox.showinfo("엑셀로 받기", msg)
            op.open_file(os.path.dirname(path))
        self.app.bg(lambda: S.ship_count(cfg, a, b, with_list=True), done, "발송 송장 목록 만드는 중...")

    # ---------------------------------------------------------------- 상태
    def refresh(self):
        if S.ship_url(self.app.cfg):
            self.url_lb.configure(text="배송 시트 연결 주소 있음")
        else:
            self.url_lb.configure(text="⚠ 배송 시트 주소가 없습니다 → 관리 탭 '구글 시트 연결'에서 넣어 주세요",
                                  foreground=T.RED)

    def _save_days(self):
        cfg = op.read_json(op.CONFIG_FILE, {})
        cfg["ship_days"] = int(self.days.get())
        op.write_json(op.CONFIG_FILE, cfg)
        self.app.cfg = op.load_config()

    # ---------------------------------------------------------------- 불러오기
    def load(self):
        cfg = self.app.cfg
        if not S.ship_url(cfg):
            messagebox.showwarning("배송", "배송 시트 주소가 없습니다.\n관리 탭 → 구글 시트 연결 → '배송 시트 주소'에 넣고 저장해 주세요.")
            return
        days = int(self.days.get())

        def work(prog):
            lotte, scans, header = S.load_sheet(cfg, days)
            scan = S.build_scan(lotte, scans)
            ids = S.order_ids(scan)
            token = op.get_access_token(cfg)
            orders = S.fetch_raw(cfg, token, ids, prog) if ids else {}
            remaining, printed, old = {}, {}, False
            if scan["waybills"]:
                remaining = S.fetch_remaining(cfg, token, days)
                printed, old = S.load_printed(cfg)
            lines = S.plan(scan, orders, remaining, printed)
            return {"scan": scan, "lines": lines, "orders": orders, "n_lotte": len(lotte), "bundle": S.bundle_panel(lines, orders, remaining, printed, scan),
                    "n_scan": len(scans), "header": header, "old_script": old}
        self.app.bg(work, self._loaded, "배송 시트·카페24 주문 확인 중...", progress=True)

    def _loaded(self, r):
        self.scan, self.lines, self.bundle = r["scan"], r["lines"], r.get("bundle", [])
        self.orders = r.get("orders") or {}
        sc = self.scan
        if not r["header"] and r["n_lotte"] == 0:
            messagebox.showwarning("배송", "'롯데택배' 탭에서 '운송장번호' 머리줄을 찾지 못했습니다.\n롯데 엑셀을 머리줄째 붙여넣어 주세요.")
        self._draw()
        sub = [f"롯데 자료 {r['n_lotte']}줄(최근 {self.days.get()}일) · 아직 처리 안 된 스캔 {r['n_scan']}줄"]
        if sc["bad"]:
            sub.append(f"잘못 찍힌 번호 {len(sc['bad'])}개(12자리 아님 — 무시)")
        if sc["unknown"]:
            sub.append(f"⚠ 롯데 자료에 없는 송장 {len(sc['unknown'])}개(기간을 늘리거나 롯데 엑셀 붙여넣기 확인)")
        if sc["other_wb"]:
            n_cp = sum(1 for x in S.other_list(sc) if x[2])
            sub.append(f"카페24 아닌 송장 {len(sc['other_wb'])}개" + (f"(쿠팡 {n_cp}개 — [찍힌 번호 문제 보기]에서 복사)" if n_cp else
                                                                 "(다른 판매처·추가배송 — 무시)"))
        if r.get("old_script"):
            sub.append("⚠ 배송 시트 Apps Script가 예전 버전이라 출력 기록을 못 읽음(새 코드로 '새 버전' 배포 필요)")
        self.sub_lb.configure(text=" · ".join(sub))
        if S.review_lines(self.lines):
            self.after(100, self.open_review)
        self.after(300, lambda: self.count_query(quiet=True))
        op.log.info(f"[배송] 불러옴: 송장 {len(sc['waybills'])}, 줄 {len(self.lines)}, 잘못 찍힘 {len(sc['bad'])}, "
                    f"롯데에 없음 {len(sc['unknown'])}")

    def _img_of(self, ln):
        if ln["kind"] == "conflict":
            return self.img["no"]
        if ln["kind"] == "done":
            return self.img["done"]
        if not ln["items"]:
            return self.img["none"]
        return self.img["on"] if ln["check"] else self.img["off"]

    def _draw(self):
        self.tree.delete(*self.tree.get_children())
        prev = None
        for i, ln in enumerate(self.lines):
            wb = ln["waybill"] if ln["waybill"] != prev else "〃"
            prev = ln["waybill"]
            order = ln["order"] + (f"  ({ln['bundle'][0]}/{ln['bundle'][1]})" if ln.get("bundle") else "")
            self.tree.insert("", "end", iid=str(i), image=self._img_of(ln),
                             values=(wb, order, ln["name"], ln["status"], len(ln["items"]) or "", ln["note"]),
                             tags=(KIND_TAG.get(ln["kind"], ""),))
        self._count()
        self._banner()
        self._head_state()
        self._fill_bundle()

    def _checkable(self):
        return [ln for ln in self.lines if ln["items"] and ln["kind"] not in ("done", "conflict")]

    def _head_state(self):
        c = self._checkable()
        self.tree.heading("#0", image=self.img["on"] if c and all(ln["check"] for ln in c) else self.img["off"])

    def _toggle_all_head(self):
        c = self._checkable()
        self._set_all(not (c and all(ln["check"] for ln in c)))

    def _make_check_images(self):
        """큰 체크 상자 그림 (20px): 켜짐 / 꺼짐 / 내보냄 ✔ / 자체배송 ⊘ / 없음"""
        from PIL import Image, ImageDraw, ImageTk
        S_, R = 22, 4

        def box(fill, border, mark=None, color="white"):
            im = Image.new("RGBA", (S_, S_), (0, 0, 0, 0))
            d = ImageDraw.Draw(im)
            if border:
                d.rounded_rectangle([1, 1, S_ - 2, S_ - 2], radius=R, fill=fill, outline=border, width=2)
            if mark == "v":
                d.line([(5, 11), (9, 15), (16, 6)], fill=color, width=3)
            elif mark == "no":
                d.ellipse([4, 4, S_ - 5, S_ - 5], outline=color, width=2)
                d.line([(7, S_ - 7), (S_ - 7, 7)], fill=color, width=2)
            elif mark == "dash":
                d.line([(7, 11), (14, 11)], fill=color, width=2)
            return ImageTk.PhotoImage(im)
        self.img = {"on": box("#1B7F3B", "#1B7F3B", "v"),
                    "off": box("#FFFFFF", "#555555"),
                    "done": box(None, None, "v", "#1B7F3B"),
                    "no": box(None, None, "no", PURPLE_INK),
                    "none": box(None, None, "dash", "#AAAAAA")}

    def _banner(self):
        b = [ln for ln in self.lines if ln["kind"] == "bundle"]
        n = [ln for ln in self.lines if ln["kind"] == "nowb"]
        c = [ln for ln in self.lines if ln["kind"] == "conflict"]
        if not (b or n or c):
            self.banner.grid_remove()
            return
        parts = []
        if b:
            parts.append(f"묶음 후보 {len(b)}건")
        if n:
            parts.append(f"송장 없는 같은 받는 분 주문 {len(n)}건(체크 {sum(1 for x in n if x['check'])})")
        if c:
            parts.append(f"자체배송으로 따로 처리할 주문 {len(c)}건")
        people = len({ln["group"] for ln in b + n + c})
        self.banner.configure(text=f"⚠ {' · '.join(parts)} ({people}명) — 누르면 확인 창을 다시 엽니다",
                              wraplength=1000, justify="left")
        self.banner.grid(row=4, column=0, sticky="we", pady=(6, 0))

    def _count(self):
        sel = S.selected(self.lines)
        ok = [ln for ln in self.lines if ln["kind"] in ("ok", "claim", "bundle") and ln["items"]]
        shipped = [ln for ln in self.lines if ln["kind"] == "shipped"]
        warn = [ln for ln in self.lines if ln["kind"] in ("claim", "err")]
        bundle = [ln for ln in self.lines if ln["kind"] == "bundle"]
        n_wb = len({ln["waybill"] for ln in self.lines})
        txt = f"찍힌 송장 {n_wb}개 · 배송할 수 있는 주문 {len(ok)}건 · 이미 배송됨 {len(shipped)}건"
        done = [ln for ln in self.lines if ln["kind"] == "done"]
        if done:
            txt += f" · 이번에 처리함 {len(done)}건"
        if bundle:
            txt += f" · 묶음 후보 {len(bundle)}건"
        if warn:
            txt += f" · ⚠ 확인 필요 {len(warn)}건"
        self.sum_lb.configure(text=txt, foreground=T.RED if warn else T.INK)
        self.sel_lb.configure(text=f"체크한 주문 {len(sel)}건 · 품목 {sum(len(ln['items']) for ln in sel)}줄")

    def _click(self, e):
        if self.tree.identify_region(e.x, e.y) not in ("tree", "cell") or self.tree.identify_column(e.x) != "#0":
            return
        iid = self.tree.identify_row(e.y)
        if iid:
            self._toggle([iid])
            return "break"

    def _toggle(self, iids):
        for iid in iids:
            ln = self.lines[int(iid)]
            if ln["kind"] == "conflict":
                self.app.flash("네이버페이↔스마트스토어 주문은 같은 송장을 못 씁니다 — 카페24에서 자체배송으로 처리하세요.")
                continue
            if ln["items"] and ln["kind"] != "done":
                ln["check"] = not ln["check"]
                self.tree.item(iid, image=self._img_of(ln))
        self._count()
        self._banner()
        self._head_state()

    def _set_all(self, on):
        for ln in self._checkable():
            ln["check"] = on
        self._draw()

    # ---------------------------------------------------------------- 묶음배송 확인 칸
    def _fill_bundle(self):
        groups = getattr(self, "bundle", []) or []
        t = self.bt
        t.configure(state="normal"); t.delete("1.0", "end")
        if not self.lines:
            t.insert("end", "[바코드 스캔 불러오기]를 누르면 여기에 보입니다.", "dim")
        elif not groups:
            t.insert("end", "확인할 고객 없음", "dim")
        copies = []
        for gi, g in enumerate(groups):
            gt = f"grp{gi}"
            t.insert("end", f"{g['name']}\n", ("name", gt))
            for e in g["entries"]:
                t.insert("end", f"  {e['mark']} {e['order']}   ", (gt,))
                t.insert("end", e["text"] + "\n", (e["tag"], gt))
                if e.get("todo"):
                    t.insert("end", e["todo"] + "\n", ("todo", gt))
            copies.append(g["copy"])
        t.configure(state="disabled")
        self.bundle_copy = "\n".join(copies)

    def _bundle_menu(self, e):
        idx = self.bt.index(f"@{e.x},{e.y}")
        gi = next((int(tg[3:]) for tg in self.bt.tag_names(idx) if tg.startswith("grp")), None)
        if gi is None or gi >= len(self.bundle or []):
            return
        g = self.bundle[gi]
        m = tk.Menu(self, tearoff=0, font=T.f(10))
        m.add_command(label=f"확인함 — {g['name']} 숨기기", command=lambda: self._hide_bundle(g))
        m.add_command(label="이 고객 복사", command=lambda: self._copy(g["copy"], "묶음배송"))
        m.tk_popup(e.x_root, e.y_root)

    def _hide_bundle(self, g):
        """처리 끝난 고객을 묶음 칸에서 숨김 — 찍힌 상자 스캔 줄에 기록해서 다른 PC에서도 안 나오게"""
        if not g.get("can_hide"):
            messagebox.showinfo("확인함", "찍힌 상자가 아직 배송 처리 전이라 지금은 숨길 수 없습니다.\n"
                                         "엑셀을 올려 배송중이 된 뒤 다시 불러오면 숨길 수 있습니다.")
            return
        if not messagebox.askyesno("확인함", f"{g['name']} 고객을 묶음배송 확인 칸에서 숨길까요?\n\n"
                                            "찍힌 상자는 이미 배송된 상자라, 배송 시트에 '배송 확인 (묶음 확인함)'을 적어 "
                                            "다른 PC에서도 더 이상 나오지 않습니다."):
            return
        cfg, rows, text = self.app.cfg, list(g["rows"]), S.stamp("배송 확인 (묶음 확인함)")

        def work():
            try:
                return ("ok", S.mark_rows(cfg, rows, text))
            except Exception as ex:
                return ("err", ex)

        def done(r):
            if r[0] != "ok":
                messagebox.showerror("확인함", f"배송 시트에 적지 못해서 숨기지 않았습니다.\n\n{r[1]}")
                return
            self.bundle = [x for x in self.bundle if x is not g]
            self._fill_bundle()
            self.app.flash(f"{g['name']} 고객을 묶음배송 칸에서 숨겼습니다 (시트에 기록함).")
        self.app.bg(work, done, "배송 시트에 적는 중...")

    def _copy_bundle(self):
        if not self.bundle_copy:
            self.app.flash("복사할 묶음배송이 없습니다.")
            return
        self._copy(self.bundle_copy, "묶음배송 확인")

    # ---------------------------------------------------------------- 롯데 엑셀 올리기
    def _enable_dnd(self, widgets):
        """끌어다 놓기 (tkinterdnd2 부품이 있을 때만 — 없으면 눌러서 파일 고르기만)"""
        self.dnd_ok = False
        try:
            from tkinterdnd2 import TkinterDnD, DND_FILES
            from tkinterdnd2.TkinterDnD import DnDWrapper
            TkinterDnD._require(self.winfo_toplevel())
            for w in widgets:
                DnDWrapper.drop_target_register(w, DND_FILES)
                DnDWrapper.dnd_bind(w, "<<Drop>>", self._on_drop)
                DnDWrapper.dnd_bind(w, "<<DropEnter>>", lambda e: (self.drop.configure(highlightbackground="#1B7F3B"), e.action)[1])
                DnDWrapper.dnd_bind(w, "<<DropLeave>>", lambda e: (self.drop.configure(highlightbackground="#B9C3BE"), e.action)[1])
            self.dnd_ok = True
        except Exception as e:
            op.log.info(f"[롯데 엑셀] 끌어다 놓기 부품 없음 → 파일 고르기만 ({type(e).__name__})")
            self.drop_lb.configure(text="롯데택배 엑셀 올리기 — 여기를 눌러 파일 고르기")

    def _on_drop(self, e):
        self.drop.configure(highlightbackground="#B9C3BE")
        try:
            paths = list(self.tk.splitlist(e.data))
        except Exception:
            paths = [e.data]
        self.after(10, lambda: self.upload_lotte(paths))
        return e.action

    def pick_lotte(self):
        from tkinter import filedialog
        paths = filedialog.askopenfilenames(title="롯데택배 엑셀 고르기",
                                            filetypes=[("엑셀 파일", "*.xlsx *.xlsm *.XLSX *.csv"), ("모든 파일", "*.*")])
        if paths:
            self.upload_lotte(list(paths))

    def _show_last_upload(self):
        S.clean_uploaded()
        last = S.last_upload()
        if last:
            self.drop_sub.configure(text=f"마지막으로 올린 것: {str(last.get('t', '')).replace('T', ' ')[5:16].replace('-', '/')} · "
                                         f"{last.get('n', 0)}줄 · {last.get('pc', '')} (올린 파일은 '택배발송 파일/롯데엑셀_올림'으로 "
                                         f"옮기고 {S.LOTTE_KEEP_DAYS}일 뒤 삭제 · 손으로 붙여넣어도 됩니다)")
        else:
            self.drop_sub.configure(text=f"올린 파일은 '택배발송 파일/롯데엑셀_올림'으로 옮기고 {S.LOTTE_KEEP_DAYS}일 뒤 삭제합니다 · "
                                         "손으로 붙여넣어도 됩니다")

    def upload_lotte(self, paths):
        cfg = self.app.cfg
        if not S.ship_url(cfg):
            messagebox.showwarning("롯데 엑셀", "배송 시트 주소가 없습니다. 관리 탭에서 먼저 넣어 주세요.")
            return
        files, bad = [], []
        for p in paths:
            try:
                h, rows = S.read_lotte_file(p)
                files.append((p, h, rows))
            except Exception as ex:
                bad.append(f"{os.path.basename(str(p))}: {ex}")
        if bad:
            messagebox.showwarning("롯데 엑셀", "읽지 못한 파일:\n\n" + "\n".join(bad))
        if not files:
            return

        def check():
            return [S.upload_lotte(cfg, h, rows, dry=True) for _, h, rows in files]

        def checked(res):
            would = sum(r.get("would", 0) for r in res)
            skipped = sum(r.get("skipped", 0) for r in res)
            names = "\n".join(f"  {os.path.basename(str(p))} · {len(rows)}줄" for p, _, rows in files)
            if not would:
                messagebox.showinfo("롯데 엑셀", f"{names}\n\n모든 송장이 이미 배송 시트에 있습니다 (건너뜀 {skipped}줄).\n"
                                              "파일은 '롯데엑셀_올림' 폴더로 옮깁니다.")
                for p, _, _ in files:
                    S.move_uploaded(p)
                return
            if not messagebox.askyesno("롯데 엑셀 올리기",
                                       f"{names}\n\n새로 올릴 줄 {would}개 · 이미 시트에 있어서 건너뛸 줄 {skipped}개\n\n"
                                       "배송 시트 '롯데택배' 탭 맨 아래에 올릴까요?"):
                return

            def up():
                return [S.upload_lotte(cfg, h, rows) for _, h, rows in files]

            def done(res2):
                added = sum(r.get("added", 0) for r in res2)
                for p, _, _ in files:
                    S.move_uploaded(p)
                S.save_last_upload(", ".join(os.path.basename(str(p)) for p, _, _ in files), added)
                op.log.info(f"[롯데 엑셀] 배송 시트에 {added}줄 올림 ({len(files)}개 파일)")
                self._show_last_upload()
                if messagebox.askyesno("롯데 엑셀", f"{added}줄을 올렸습니다.\n\n바로 [바코드 스캔 불러오기]를 할까요?"):
                    self.load()
            self.app.bg(up, done, "배송 시트에 롯데 엑셀 올리는 중...")
        self.app.bg(check, checked, "배송 시트와 비교하는 중...")

    def show_problems(self):
        sc = self.scan
        if not sc:
            return
        parts = []
        others = S.other_list(sc)
        coupang = [(w, raw) for w, raw, cp in others if cp]
        if coupang:
            parts.append(f"쿠팡 송장 {len(coupang)}개 (묶음배송번호   송장번호 · 쿠팡 Wing에서 발송 처리):\n"
                         + "\n".join(f"  {raw}   {w}" for w, raw in coupang))
        rest = [(w, raw) for w, raw, cp in others if not cp]
        if rest:
            parts.append("그 밖의 카페24 아닌 송장 (다른 판매처·추가배송):\n"
                         + "\n".join(f"  {w}" + (f"   ({raw[:20]})" if raw else "") for w, raw in rest[:40]))
        if sc["unknown"]:
            parts.append("롯데 자료(최근 기간)에 없는 12자리 송장:\n" + "\n".join(f"  {w}" for w in list(sc["unknown"])[:40]))
        if sc["bad"]:
            parts.append(f"12자리가 아닌 번호 {len(sc['bad'])}개 (예: {', '.join(sc['bad_samples'])})")
        if not parts:
            messagebox.showinfo("찍힌 번호 문제", "문제 있는 번호가 없습니다.")
            return
        win = tk.Toplevel(self)
        win.title("찍힌 번호 문제"); win.configure(bg=T.BG); win.transient(self.winfo_toplevel())
        t = T.text_box(tk.Text(win, width=60, height=26, wrap="word"))
        t.pack(fill="both", expand=True, padx=12, pady=(12, 6))
        t.insert("1.0", "\n\n".join(parts)); t.configure(state="disabled")
        bf = ttk.Frame(win, style="Page.TFrame"); bf.pack(fill="x", padx=12, pady=(0, 12))
        if coupang:
            def cp_coupang():
                rows = [["묶음배송번호", "송장번호"]] + [[raw, w] for w, raw in coupang]
                as_text = copy_text_cells(self, rows)
                self.app.flash(f"쿠팡 송장 {len(coupang)}개 복사함 (묶음배송번호·송장번호"
                               + (" · 엑셀에 텍스트로 붙음)" if as_text else ")"))
            ttk.Button(bf, text=f"쿠팡 송장 복사 ({len(coupang)}개)", style="Accent.TButton", command=cp_coupang).pack(side="left")
            ttk.Label(bf, text="  엑셀 '바코드찍은것 복사' 시트 A1에 Ctrl+V — 묶음배송번호·송장번호가 깨지지 않고 텍스트로 들어갑니다",
                      style="PageHint.TLabel", wraplength=380).pack(side="left")
        ttk.Button(bf, text="닫기", command=win.destroy).pack(side="right")

    # ---------------------------------------------------------------- 처리
    def _after(self, done_orders, mark_text):
        """처리한 주문 표시 + 시트 '처리결과' 칸에 결과 기록"""
        cfg, sc = self.app.cfg, self.scan
        rows, old_rows = S.rows_to_mark(sc, self.lines, done_orders)
        bad, other = list(sc["bad"]), [r for rs in sc["other_wb"].values() for r in rs]
        for ln in self.lines:
            if ln["order"] in done_orders:
                ln.update(kind="done", check=False, note=(mark_text + (" · " + ln["note"] if ln["note"] else "")))
        self._draw()

        def work():
            n = S.mark_rows(cfg, rows, S.stamp(mark_text))
            for text, rs in old_rows.items():
                S.mark_rows(cfg, rs, S.stamp(text))
            S.mark_rows(cfg, bad, "잘못 찍힘(무시)")
            S.mark_rows(cfg, other, "카페24 아님(무시)")
            return n
        self.app.bg(work, lambda n: self.app.flash(f"바코드스캔 탭 {n}줄 '처리결과' 칸에 결과({mark_text})를 적었습니다."),
                    "배송 시트에 결과 적는 중...", busy=False)

    def make_csv(self):
        sel = S.selected(self.lines)
        if not sel:
            messagebox.showinfo("일괄배송 엑셀", "체크한 주문이 없습니다. [바코드 스캔 불러오기]부터 해 주세요.")
            return
        warn = [ln for ln in sel if ln["kind"] in ("claim", "bundle", "nowb")]
        off = [ln for ln in self.lines if ln["kind"] == "nowb" and not ln["check"]]
        msg = f"주문 {len(sel)}건(품목 {sum(len(ln['items']) for ln in sel)}줄)으로 카페24 일괄배송 엑셀을 만들까요?"
        if warn:
            msg += f"\n\n노란·주황·빨간 줄 {len(warn)}건도 체크돼 있습니다. 한 번 더 확인해 주세요."
        if off:
            msg += (f"\n\n송장 없는 같은 받는 분 주문 {len(off)}건은 이번에 안 보냅니다:\n"
                    + "\n".join(f"  {ln['order']} {ln['name']}" for ln in off[:8]))
        if not messagebox.askyesno("일괄배송 엑셀", msg):
            return
        try:
            path, n_o, n_i = S.write_csv(self.lines)
        except Exception as e:
            messagebox.showerror("일괄배송 엑셀", f"만들지 못했습니다 (같은 이름 파일이 열려 있으면 닫아 주세요).\n\n{e}")
            return
        op.log.info(f"[배송] 일괄배송 엑셀: {path} (주문 {n_o}, 품목 {n_i})")
        conf = [ln for ln in self.lines if ln["kind"] == "conflict"]
        self._after({ln["order"] for ln in sel}, S.EXCEL_MARK)
        txt = (f"만들었습니다: {os.path.basename(str(path))}\n주문 {n_o}건 · 품목 {n_i}줄\n\n"
               "카페24 → 배송 준비중 관리 → [송장번호 일괄받기]에서 이 파일을 올려 주세요.\n"
               "(올리기 전까지는 다음에 불러올 때 '엑셀 만들었지만 아직 배송준비중'으로 다시 보입니다)")
        if conf:
            txt += ("\n\n⚠ 자체배송으로 따로 처리할 주문 (엑셀에 안 들어감):\n"
                    + "\n".join(f"  {ln['order']} · {ln['place']} · {ln['name']}" for ln in conf))
        messagebox.showinfo("일괄배송 엑셀", txt)
        op.open_file(os.path.dirname(str(path)))

    def ship_direct(self):
        """체크한 주문을 카페24에 바로 송장번호 + 롯데택배 + 배송중으로 처리 (엑셀 업로드 없이)"""
        sel = S.selected(self.lines)
        if not sel:
            messagebox.showinfo("카페24에 바로 배송 처리", "체크한 주문이 없습니다. [바코드 스캔 불러오기]부터 해 주세요.")
            return
        if op.has_scope("mall.write_order") is False:
            messagebox.showwarning("카페24에 바로 배송 처리",
                                   "이 PC의 카페24 인증에는 '주문 쓰기' 권한이 없습니다.\n\n"
                                   "관리 탭 → [① 인증 시작] → 승인 → 주소 붙여넣기 → [② 인증 완료]로 한 번 다시 인증해 주세요.\n"
                                   "(그전까지는 [카페24 일괄배송 엑셀 만들기]를 쓰시면 됩니다)")
            return
        warn = [ln for ln in sel if ln["kind"] in ("claim", "bundle", "nowb")]
        off = [ln for ln in self.lines if ln["kind"] == "nowb" and not ln["check"]]
        msg = (f"주문 {len(sel)}건(품목 {sum(len(ln['items']) for ln in sel)}줄)을 카페24에 바로\n"
               "송장번호 + 롯데택배 + '배송중'으로 처리할까요?\n\n"
               "※ 엑셀 업로드와 같은 처리입니다. 처리하면 손님께 배송 알림이 가고, 되돌리려면 카페24에서 직접 고쳐야 합니다.")
        if warn:
            msg += f"\n\n노란·주황·빨간 줄 {len(warn)}건도 체크돼 있습니다. 한 번 더 확인해 주세요."
        if off:
            msg += (f"\n\n송장 없는 같은 받는 분 주문 {len(off)}건은 이번에 안 보냅니다:\n"
                    + "\n".join(f"  {ln['order']} {ln['name']}" for ln in off[:8]))
        if not messagebox.askyesno("카페24에 바로 배송 처리", msg):
            return
        cfg, orders = self.app.cfg, getattr(self, "orders", {})
        todo = list(sel)

        def work(prog):
            token = op.get_access_token(cfg)
            code = S.lotte_code(cfg, token, orders)
            res = []
            for k, ln in enumerate(todo):
                prog(k, len(todo))
                try:
                    ok, why = S.ship_one(cfg, token, ln, code)
                except op.AuthError as e:
                    ok, why = False, f"인증 오류 — 관리 탭에서 다시 인증해 주세요 ({e})"
                except Exception as e:
                    ok, why = False, f"오류: {e}"
                res.append((ln, ok, why))
                op.log.info(f"[배송] 바로 처리 {ln['order']} 송장 {ln['waybill']} 품목 {len(ln['items'])}: {why}")
                if not ok and ("403" in why or "인증" in why):
                    res += [(x, False, "처리 안 함 (권한·인증 문제로 멈춤)") for x in todo[k + 1:]]
                    break
                time.sleep(0.3)
            prog(len(todo), len(todo))
            return res

        def done(res):
            ok_orders = {ln["order"] for ln, ok, _ in res if ok}
            fails = [(ln, why) for ln, ok, why in res if not ok]
            for ln, why in fails:
                ln["note"] = f"⚠ 바로 처리 실패: {why}"
            if ok_orders:
                self._after(ok_orders, S.DIRECT_MARK)
            else:
                self._draw()
            conf = [ln for ln in self.lines if ln["kind"] == "conflict"]
            txt = f"카페24에 배송중으로 처리: 주문 {len(ok_orders)}건"
            if fails:
                txt += f"\n\n⚠ 처리 못 한 주문 {len(fails)}건 (표에 그대로 체크돼 있습니다):\n" + "\n".join(
                    f"  {ln['order']} · {why}" for ln, why in fails[:12])
                if len(fails) > 12:
                    txt += f"\n  … 외 {len(fails) - 12}건"
                txt += "\n\n다시 누르면 남은 주문만 다시 시도합니다. 계속 안 되면 [일괄배송 엑셀 만들기]로 처리해 주세요."
            if conf:
                txt += ("\n\n⚠ 자체배송(직접전달)으로 따로 처리할 주문:\n"
                        + "\n".join(f"  {ln['order']} · {ln['place']} · {ln['name']}" for ln in conf))
            (messagebox.showwarning if fails else messagebox.showinfo)("카페24에 바로 배송 처리", txt)
        self.app.bg(work, done, "카페24에 배송 처리하는 중", progress=True)

    def _menu(self, e):
        iid = self.tree.identify_row(e.y)
        if not iid:
            return
        self.tree.selection_set(iid)
        ln = self.lines[int(iid)]
        m = tk.Menu(self, tearoff=0, font=T.f(10))
        m.add_command(label=f"주문번호 복사  · {ln['order']}", command=lambda: self._copy(ln["order"], "주문번호"))
        m.add_command(label=f"송장번호 복사  · {ln['waybill']}", command=lambda: self._copy(ln["waybill"], "송장번호"))
        if ln.get("own_wb"):
            m.add_command(label=f"이 주문의 원래 송장 복사  · {ln['own_wb']}", command=lambda: self._copy(ln["own_wb"], "송장번호"))
        m.add_separator()
        m.add_command(label=f"목록에서 빼기  · 송장 {ln['waybill']}", command=lambda: self.exclude(ln))
        m.add_separator()
        m.add_command(label="확인 창 다시 열기", command=self.open_review)
        m.tk_popup(e.x_root, e.y_root)

    def exclude(self, ln, after=None):
        """송장 하나를 목록에서 빼기 — 시트 '처리결과' 칸에 적어서 다른 PC에서도 안 나오게"""
        wb = ln["waybill"]
        info = (self.scan or {}).get("waybills", {}).get(wb)
        if not info or not info.get("rows"):
            messagebox.showinfo("목록에서 빼기", "이 줄은 시트에서 찾을 스캔 줄이 없습니다.")
            return
        orders = list(dict.fromkeys(x["order"] for x in self.lines if x["waybill"] == wb))
        msg = (f"송장 {wb}을(를) 목록에서 뺄까요?\n\n같이 빠지는 주문: {', '.join(orders)}\n\n"
               f"배송 시트 바코드스캔 탭의 스캔 줄 {len(info['rows'])}개 '처리결과' 칸에 '목록에서 뺌'이 적혀 "
               "다른 PC에서도 더 이상 나오지 않습니다.\n(시트에서 그 글을 지우면 다시 나옵니다)")
        if not messagebox.askyesno("목록에서 빼기", msg, parent=self.winfo_toplevel() if after is None else after[0]):
            return
        cfg, rows, text = self.app.cfg, list(info["rows"]), S.stamp("목록에서 뺌")

        def work():
            try:
                return ("ok", S.mark_rows(cfg, rows, text))
            except Exception as e:
                return ("err", e)

        def done(r):
            if r[0] != "ok":
                messagebox.showerror("목록에서 빼기", f"배송 시트에 적지 못해서 빼지 않았습니다.\n잠시 뒤 다시 해 주세요.\n\n{r[1]}")
                return
            self.lines = [x for x in self.lines if x["waybill"] != wb]
            self.scan["waybills"].pop(wb, None)
            self.bundle = [g for g in (self.bundle or []) if not any(e["order"] in orders for e in g["entries"])]
            self._draw()
            op.log.info(f"[배송] 목록에서 뺌: 송장 {wb} (주문 {', '.join(orders)})")
            self.app.flash(f"송장 {wb}을(를) 목록에서 뺐습니다 (시트에 기록함).")
            if after:
                after[1]()
        self.app.bg(work, done, "배송 시트에 적는 중...")

    def _copy(self, text, what):
        self.clipboard_clear(); self.clipboard_append(text); self.update()
        lines = text.splitlines()
        self.app.flash(f"{what} 복사함: {lines[0] if lines else ''}" + (f" 외 {len(lines) - 1}줄" if len(lines) > 1 else ""))

    def open_review(self):
        rl = S.review_lines(self.lines)
        if rl:
            ReviewDialog(self, rl)


class ReviewDialog(tk.Toplevel):
    """불러온 직후 '확인할 주문' 창 — 받는 분별로 묶음 후보·송장 없는 주문·자체배송·취소 신청을 보여주고 바로 체크/해제"""

    def __init__(self, tab, lines):
        super().__init__(tab.app)
        self.tab, self.lines = tab, lines
        self.state_ = {id(ln): ln["check"] for ln in lines}
        self.title("확인할 주문")
        self.configure(background=T.CARD)
        self.transient(tab.app)
        need = [ln for ln in lines if ln["kind"] in ("bundle", "nowb", "conflict", "claim")]
        outer = ttk.Frame(self, padding=16); outer.pack(fill="both", expand=True)
        ttk.Label(outer, text=f"확인할 주문 {len(need)}건", style="Title.TLabel").pack(anchor="w")
        ttk.Label(outer, text="여기서 ☑/☐를 누르고 [이대로 적용]을 누르면 표에 반영됩니다. ⊘ 줄은 엑셀에서 빠지니 카페24에서 "
                              "자체배송으로 따로 처리하세요.", style="Hint.TLabel", wraplength=640, justify="left").pack(
            anchor="w", pady=(2, 8))
        # 스크롤 영역
        wrap = ttk.Frame(outer); wrap.pack(fill="both", expand=True)
        cv = tk.Canvas(wrap, background=T.CARD, highlightthickness=0, width=660, height=min(460, 60 + 34 * len(lines)))
        sb = ttk.Scrollbar(wrap, orient="vertical", command=cv.yview)
        body = ttk.Frame(cv)
        body.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.create_window((0, 0), window=body, anchor="nw")
        cv.configure(yscrollcommand=sb.set)
        cv.pack(side="left", fill="both", expand=True); sb.pack(side="left", fill="y")
        cv.bind_all("<MouseWheel>", lambda e: cv.yview_scroll(-1 if e.delta > 0 else 1, "units"))
        self.bind("<Destroy>", lambda e: cv.unbind_all("<MouseWheel>") if e.widget is self else None)

        groups = {}
        for ln in lines:
            key = ln["group"] if any(x["group"] == ln["group"] and x["kind"] in ("bundle", "nowb", "conflict")
                                     for x in lines) else "claim"
            groups.setdefault(key, []).append(ln)
        self.marks = {}
        r = 0
        for key, lns in groups.items():
            if key == "claim":
                title = "취소·반품 신청 있음"
            else:
                head = lns[0]
                title = f"{head['name']}  · 찍힌 상자 {head['waybill']}"
            ttk.Label(body, text=title, font=T.f(10, True)).grid(row=r, column=0, columnspan=4, sticky="w", pady=(8, 2))
            r += 1
            for ln in lns:
                bg, fg = {"bundle": (YELLOW, BROWN), "nowb": (ORANGE, BROWN), "conflict": (PURPLE, PURPLE_INK),
                          "claim": (T.CARD, T.RED)}.get(ln["kind"], (T.CARD, T.INK))
                if ln["kind"] in ("ok",) and ln["role"] == "scan":
                    mark, note = "✔", f"찍힌 주문 · {ln['place'] or ''}".rstrip(" ·")
                elif ln["kind"] == "conflict":
                    mark, note = "⊘", ln["note"]
                elif ln["kind"] in ("shipped", "extra", "wait", "err", "done"):
                    mark, note, fg = "–", ln["note"], "#9A9A9A"
                elif not ln["items"]:
                    mark, note = "·", ln["note"] + "  (오른쪽 클릭 → 목록에서 빼기)"
                else:
                    mark, note = ("☑" if ln["check"] else "☐"), ln["note"]
                    if ln["kind"] == "claim" and ln["role"] == "scan" and key != "claim":
                        note = "찍힌 주문 · " + note
                lb = tk.Label(body, text=mark, bg=bg, fg=fg, width=3, font=T.f(11),
                              cursor="hand2" if mark in ("☑", "☐") else "")
                lb.grid(row=r, column=0, sticky="nsew")
                l1 = tk.Label(body, text=ln["order"], bg=bg, fg=fg, anchor="w", padx=6, font=T.f(10))
                l1.grid(row=r, column=1, sticky="nsew")
                l2 = tk.Label(body, text=note, bg=bg, fg=fg, anchor="w", padx=6, font=T.f(10), wraplength=430,
                              justify="left")
                l2.grid(row=r, column=2, sticky="nsew")
                for w in (lb, l1, l2):
                    w.bind("<Button-3>", lambda e, ln=ln: self.menu(e, ln))
                if ln["kind"] == "conflict":
                    ttk.Button(body, text="복사", width=5, command=lambda o=ln["order"]: tab._copy(o, "주문번호")).grid(
                        row=r, column=3, padx=(4, 0), pady=1)
                if mark in ("☑", "☐"):
                    self.marks[id(ln)] = lb
                    lb.bind("<Button-1>", lambda e, ln=ln: self.flip(ln))
                r += 1
        bf = ttk.Frame(outer); bf.pack(fill="x", pady=(12, 0))
        n_conf = sum(1 for ln in lines if ln["kind"] == "conflict")
        if n_conf:
            ttk.Label(bf, text=f"⊘ 자체배송 {n_conf}건은 엑셀에서 빠지고, 엑셀을 만든 뒤 다시 알려드립니다",
                      style="Hint.TLabel").pack(side="left")
        ttk.Button(bf, text="이대로 적용", style="Accent.TButton", command=self.apply).pack(side="right")
        ttk.Button(bf, text="나중에 표에서", command=self.destroy).pack(side="right", padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
        self.update_idletasks()
        app = tab.app
        x = app.winfo_rootx() + (app.winfo_width() - self.winfo_width()) // 2
        self.geometry(f"+{max(0, x)}+{max(0, app.winfo_rooty() + 60)}")
        self.grab_set()
        self.focus_set()

    def menu(self, e, ln):
        m = tk.Menu(self, tearoff=0, font=T.f(10))
        m.add_command(label=f"주문번호 복사  · {ln['order']}", command=lambda: self.tab._copy(ln["order"], "주문번호"))
        m.add_separator()
        m.add_command(label=f"목록에서 빼기  · 송장 {ln['waybill']}", command=lambda: self.exclude(ln))
        m.tk_popup(e.x_root, e.y_root)

    def exclude(self, ln):
        # 지금까지 누른 체크는 먼저 표에 반영하고, 빼고 나면 창을 새로 염
        for x in self.lines:
            if id(x) in self.marks:
                x["check"] = self.state_[id(x)]
        tab = self.tab

        def reopen():
            if self.winfo_exists():
                self.destroy()
            tab.open_review()
        tab.exclude(ln, after=(self, reopen))

    def flip(self, ln):
        self.state_[id(ln)] = not self.state_[id(ln)]
        self.marks[id(ln)].configure(text="☑" if self.state_[id(ln)] else "☐")

    def apply(self):
        for ln in self.lines:
            if id(ln) in self.marks:
                ln["check"] = self.state_[id(ln)]
        self.destroy()
        self.tab._draw()
