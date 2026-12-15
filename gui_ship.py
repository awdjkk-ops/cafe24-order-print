# -*- coding: utf-8 -*-
"""통합 창 - '배송' 탭: 바코드로 찍은 송장 → 카페24 배송 처리 (일괄배송 엑셀 / 바로 처리)"""
import os
import tkinter as tk
from tkinter import ttk, messagebox

import courier as C
import order_print as op
import shipping as S
import theme as T
from gui_schedule import hint

COLS = [("chk", "", 34), ("wb", "송장번호", 120), ("order", "주문번호", 150), ("name", "받는 분", 80),
        ("status", "카페24 상태", 150), ("items", "품목", 50), ("note", "비고", 420)]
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

        top = ttk.LabelFrame(self, text=" 배송 처리 (바코드로 찍은 송장 → 카페24) ", padding=10)
        top.grid(row=0, column=0, sticky="we")
        hint(top, "배송 시트의 '롯데택배' 탭(롯데 엑셀 붙여넣기)과 '바코드스캔' 탭(A칸에 찍은 송장)을 읽어, 찍힌 상자의 "
                  "카페24 주문 중 '배송준비중' 품목만 배송 처리합니다. 처리가 끝난 스캔 줄은 B칸에 결과가 적혀 다음부터 "
                  "나오지 않습니다. 두 PC에서 함께 써도 이미 배송된 주문은 건너뜁니다.",
             row=0, column=0, columnspan=6, sticky="w", pady=(0, 8), wrap=900)
        ttk.Label(top, text="롯데 자료 읽을 기간: 최근").grid(row=1, column=0, sticky="w")
        self.days = tk.StringVar(value=str((app.cfg or {}).get("ship_days", 5)))
        sp = ttk.Spinbox(top, from_=5, to=30, increment=1, width=4, textvariable=self.days, state="readonly",
                         command=self._save_days)
        sp.grid(row=1, column=1, sticky="w", padx=(4, 2))
        ttk.Label(top, text="일 (5~30일, 오래된 상자를 찍었으면 늘려 주세요)").grid(row=1, column=2, sticky="w")
        ttk.Button(top, text="바코드 스캔 불러오기", style="Accent.TButton", command=self.load).grid(
            row=1, column=3, sticky="w", padx=(16, 0))
        self.url_lb = ttk.Label(top, text="", style="Hint.TLabel")
        self.url_lb.grid(row=1, column=4, sticky="w", padx=(10, 0))

        self.sum_lb = ttk.Label(self, text="[바코드 스캔 불러오기]를 누르세요.", style="PageTitle.TLabel")
        self.sum_lb.grid(row=1, column=0, sticky="w", pady=(12, 2))
        self.sub_lb = ttk.Label(self, text="", style="PageHint.TLabel", wraplength=1000, justify="left")
        self.sub_lb.grid(row=2, column=0, sticky="w")

        self.banner = tk.Label(self, text="", bg=YELLOW, fg=BROWN, anchor="w", padx=10, pady=6, cursor="hand2",
                               font=T.f(10, True))
        self.banner.bind("<Button-1>", lambda e: self.open_review())
        lf = ttk.Frame(self, width=1000, height=430); lf.grid(row=4, column=0, sticky="nsew", pady=(6, 0))
        lf.grid_propagate(False)
        lf.columnconfigure(0, weight=1); lf.rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(lf, columns=[c[0] for c in COLS], show="headings", selectmode="extended")
        for k, t, w in COLS:
            self.tree.heading(k, text=t)
            self.tree.column(k, width=w, minwidth=30, stretch=False, anchor="center" if k in ("chk", "items") else "w")
        self.tree.tag_configure("red", foreground=T.RED)
        self.tree.tag_configure("gray", foreground="#9A9A9A")
        self.tree.tag_configure("yellow", background=YELLOW, foreground=BROWN)
        self.tree.tag_configure("orange", background=ORANGE, foreground=BROWN)
        self.tree.tag_configure("purple", background=PURPLE, foreground=PURPLE_INK)
        self.tree.tag_configure("sep", foreground=T.INK)
        self.tree.tag_configure("done", foreground="#1B7F3B", background=T.HILITE)
        self.tree.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(lf, orient="vertical", command=self.tree.yview); sb.grid(row=0, column=1, sticky="ns")
        hsb = ttk.Scrollbar(lf, orient="horizontal", command=self.tree.xview); hsb.grid(row=1, column=0, sticky="we")
        self.tree.configure(yscrollcommand=sb.set, xscrollcommand=hsb.set)
        self.tree.bind("<Button-1>", self._click)
        self.tree.bind("<space>", lambda e: self._toggle(self.tree.selection()))
        self.tree.bind("<Button-3>", self._menu)
        self.tree.bind("<Shift-MouseWheel>", lambda e: self.tree.xview_scroll(-1 if e.delta > 0 else 1, "units"))

        bf = ttk.Frame(self, style="Page.TFrame"); bf.grid(row=5, column=0, sticky="we", pady=(8, 0))
        ttk.Button(bf, text="모두 체크", command=lambda: self._set_all(True), style="Page.TButton").pack(side="left")
        ttk.Button(bf, text="모두 해제", command=lambda: self._set_all(False), style="Page.TButton").pack(side="left", padx=6)
        ttk.Button(bf, text="찍힌 번호 문제 보기", command=self.show_problems, style="Page.TButton").pack(side="left")
        ttk.Button(bf, text="카페24에 바로 배송 처리", command=self.ship_direct, style="Page.TButton").pack(side="right")
        ttk.Button(bf, text="카페24 일괄배송 엑셀 만들기", style="Page.Accent.TButton", command=self.make_csv).pack(
            side="right", padx=6)
        self.sel_lb = ttk.Label(bf, text="", style="PageHint.TLabel"); self.sel_lb.pack(side="left", padx=(12, 0))
        hint(self, "체크(☑) 칸을 누르면 이번에 보낼지 정합니다. 노란 줄 = 묶음 후보(같은 받는 분, 송장이 안 찍힌 주문 · 기본 체크), "
                   "주황 줄 = 송장 없는 같은 받는 분 주문(늦게 들어와 같이 넣었을 수 있음 · 기본 해제), 보라 줄 = 네이버페이↔스마트스토어라 "
                   "같은 송장 불가(엑셀에서 빠짐 → 카페24에서 자체배송), 빨간 줄 = 취소·반품 신청, 회색 = 이미 배송됨·추가 상자 등 건너뜀. "
                   "한 주문이 상자 여러 개면 처음 찍힌 송장 하나로 주문 전체를 처리합니다. 엑셀 파일은 '택배발송 파일' 폴더에 "
                   "'일괄배송_날짜_시간.csv'로 저장되며, 카페24 배송준비중 관리 → [송장번호 일괄받기]에서 올리면 됩니다.",
             row=6, column=0, sticky="w", pady=(8, 0), wrap=1000, page=True)
        self.refresh()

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
            return {"scan": scan, "lines": S.plan(scan, orders, remaining, printed), "n_lotte": len(lotte),
                    "n_scan": len(scans), "header": header, "old_script": old}
        self.app.bg(work, self._loaded, "배송 시트·카페24 주문 확인 중...", progress=True)

    def _loaded(self, r):
        self.scan, self.lines = r["scan"], r["lines"]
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
            sub.append(f"카페24 아닌 송장 {len(sc['other_wb'])}개(다른 판매처·추가배송 — 무시)")
        if r.get("old_script"):
            sub.append("⚠ 배송 시트 Apps Script가 예전 버전이라 출력 기록을 못 읽음(새 코드로 '새 버전' 배포 필요)")
        self.sub_lb.configure(text=" · ".join(sub))
        if S.review_lines(self.lines):
            self.after(100, self.open_review)
        op.log.info(f"[배송] 불러옴: 송장 {len(sc['waybills'])}, 줄 {len(self.lines)}, 잘못 찍힘 {len(sc['bad'])}, "
                    f"롯데에 없음 {len(sc['unknown'])}")

    def _draw(self):
        self.tree.delete(*self.tree.get_children())
        prev = None
        for i, ln in enumerate(self.lines):
            if ln["kind"] == "conflict":
                chk = "⊘"
            else:
                chk = ("☑" if ln["check"] else "☐") if ln["items"] and ln["kind"] != "done" else ("✔" if ln["kind"] == "done" else "–")
            wb = ln["waybill"] if ln["waybill"] != prev else "〃"
            prev = ln["waybill"]
            order = ln["order"] + (f"  ({ln['bundle'][0]}/{ln['bundle'][1]})" if ln.get("bundle") else "")
            self.tree.insert("", "end", iid=str(i), values=(chk, wb, order, ln["name"], ln["status"],
                                                           len(ln["items"]) or "", ln["note"]),
                             tags=(KIND_TAG.get(ln["kind"], ""),))
        self._count()
        self._banner()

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
        self.banner.grid(row=3, column=0, sticky="we", pady=(6, 0))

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
        if self.tree.identify_region(e.x, e.y) != "cell" or self.tree.identify_column(e.x) != "#1":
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
                v = list(self.tree.item(iid, "values")); v[0] = "☑" if ln["check"] else "☐"
                self.tree.item(iid, values=v)
        self._count()
        self._banner()

    def _set_all(self, on):
        for ln in self.lines:
            if ln["items"] and ln["kind"] not in ("done", "conflict"):
                ln["check"] = on
        self._draw()

    def show_problems(self):
        sc = self.scan
        if not sc:
            return
        parts = []
        if sc["unknown"]:
            parts.append("롯데 자료(최근 기간)에 없는 12자리 송장:\n" + "\n".join(f"  {w}" for w in list(sc["unknown"])[:40]))
        if sc["bad"]:
            parts.append(f"12자리가 아닌 번호 {len(sc['bad'])}개 (예: {', '.join(sc['bad_samples'])})")
        if sc["other_wb"]:
            parts.append("카페24 주문번호가 없는 송장 (다른 판매처·추가배송):\n" + "\n".join(f"  {w}" for w in list(sc["other_wb"])[:40]))
        messagebox.showinfo("찍힌 번호 문제", "\n\n".join(parts) or "문제 있는 번호가 없습니다.")

    # ---------------------------------------------------------------- 처리
    def _after(self, done_orders, mark_text):
        """처리한 주문 표시 + 시트 B칸에 결과 기록"""
        cfg, sc = self.app.cfg, self.scan
        rows, shipped_rows = S.rows_to_mark(sc, self.lines, done_orders)
        bad, other = list(sc["bad"]), [r for rs in sc["other_wb"].values() for r in rs]
        for ln in self.lines:
            if ln["order"] in done_orders:
                ln.update(kind="done", check=False, note=(mark_text + (" · " + ln["note"] if ln["note"] else "")))
        self._draw()

        def work():
            n = S.mark_rows(cfg, rows, S.stamp(mark_text))
            S.mark_rows(cfg, shipped_rows, S.stamp("배송 확인"))
            S.mark_rows(cfg, bad, "잘못 찍힘(무시)")
            S.mark_rows(cfg, other, "카페24 아님(무시)")
            return n
        self.app.bg(work, lambda n: self.app.flash(f"바코드스캔 탭 {n}줄 B칸에 결과({mark_text})를 적었습니다."),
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
        messagebox.showinfo("카페24에 바로 배송 처리",
                            "이 기능은 마지막 단계에서 켜집니다.\n\n카페24 앱에 '주문 쓰기' 권한을 추가하고 다시 인증해야 "
                            "쓸 수 있습니다. 그전까지는 [카페24 일괄배송 엑셀 만들기]를 써 주세요.")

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
        m.add_command(label="확인 창 다시 열기", command=self.open_review)
        m.tk_popup(e.x_root, e.y_root)

    def _copy(self, text, what):
        self.clipboard_clear(); self.clipboard_append(text); self.update()
        self.app.flash(f"{what} 복사함: {text}")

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
                else:
                    mark, note = ("☑" if ln["check"] else "☐"), ln["note"]
                    if ln["kind"] == "claim" and ln["role"] == "scan" and key != "claim":
                        note = "찍힌 주문 · " + note
                lb = tk.Label(body, text=mark, bg=bg, fg=fg, width=3, font=T.f(11),
                              cursor="hand2" if mark in ("☑", "☐") else "")
                lb.grid(row=r, column=0, sticky="nsew")
                tk.Label(body, text=ln["order"], bg=bg, fg=fg, anchor="w", padx=6, font=T.f(10)).grid(
                    row=r, column=1, sticky="nsew")
                tk.Label(body, text=note, bg=bg, fg=fg, anchor="w", padx=6, font=T.f(10), wraplength=430,
                         justify="left").grid(row=r, column=2, sticky="nsew")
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

    def flip(self, ln):
        self.state_[id(ln)] = not self.state_[id(ln)]
        self.marks[id(ln)].configure(text="☑" if self.state_[id(ln)] else "☐")

    def apply(self):
        for ln in self.lines:
            if id(ln) in self.marks:
                ln["check"] = self.state_[id(ln)]
        self.destroy()
        self.tab._draw()
