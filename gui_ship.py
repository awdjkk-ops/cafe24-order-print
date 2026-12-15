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
            "done": "done"}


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

        lf = ttk.Frame(self, width=1000, height=430); lf.grid(row=3, column=0, sticky="nsew", pady=(6, 0))
        lf.grid_propagate(False)
        lf.columnconfigure(0, weight=1); lf.rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(lf, columns=[c[0] for c in COLS], show="headings", selectmode="extended")
        for k, t, w in COLS:
            self.tree.heading(k, text=t)
            self.tree.column(k, width=w, minwidth=30, stretch=False, anchor="center" if k in ("chk", "items") else "w")
        self.tree.tag_configure("red", foreground=T.RED)
        self.tree.tag_configure("gray", foreground="#9A9A9A")
        self.tree.tag_configure("yellow", background="#FFF6CC")
        self.tree.tag_configure("done", foreground="#1B7F3B", background=T.HILITE)
        self.tree.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(lf, orient="vertical", command=self.tree.yview); sb.grid(row=0, column=1, sticky="ns")
        hsb = ttk.Scrollbar(lf, orient="horizontal", command=self.tree.xview); hsb.grid(row=1, column=0, sticky="we")
        self.tree.configure(yscrollcommand=sb.set, xscrollcommand=hsb.set)
        self.tree.bind("<Button-1>", self._click)
        self.tree.bind("<space>", lambda e: self._toggle(self.tree.selection()))
        self.tree.bind("<Shift-MouseWheel>", lambda e: self.tree.xview_scroll(-1 if e.delta > 0 else 1, "units"))

        bf = ttk.Frame(self, style="Page.TFrame"); bf.grid(row=4, column=0, sticky="we", pady=(8, 0))
        ttk.Button(bf, text="모두 체크", command=lambda: self._set_all(True), style="Page.TButton").pack(side="left")
        ttk.Button(bf, text="모두 해제", command=lambda: self._set_all(False), style="Page.TButton").pack(side="left", padx=6)
        ttk.Button(bf, text="찍힌 번호 문제 보기", command=self.show_problems, style="Page.TButton").pack(side="left")
        ttk.Button(bf, text="카페24에 바로 배송 처리", command=self.ship_direct, style="Page.TButton").pack(side="right")
        ttk.Button(bf, text="카페24 일괄배송 엑셀 만들기", style="Page.Accent.TButton", command=self.make_csv).pack(
            side="right", padx=6)
        self.sel_lb = ttk.Label(bf, text="", style="PageHint.TLabel"); self.sel_lb.pack(side="left", padx=(12, 0))
        hint(self, "체크(☑) 칸을 누르면 이번에 보낼지 정합니다. 노란 줄 = 묶음 후보(같은 받는 분인데 송장이 안 찍힌 주문 — "
                   "같은 상자로 나가면 체크, 아니면 해제), 빨간 줄 = 취소·반품 신청 등 확인 필요, 회색 = 이미 배송됨·추가 상자 등 건너뜀. "
                   "한 주문이 상자 여러 개면 처음 찍힌 송장 하나로 주문 전체를 처리합니다. 엑셀 파일은 '택배발송 파일' 폴더에 "
                   "'일괄배송_날짜_시간.csv'로 저장되며, 카페24 배송준비중 관리 → [송장번호 일괄받기]에서 올리면 됩니다.",
             row=5, column=0, sticky="w", pady=(8, 0), wrap=1000, page=True)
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
            orders = S.fetch_raw(cfg, op.get_access_token(cfg), ids, prog) if ids else {}
            return {"scan": scan, "lines": S.plan(scan, orders), "n_lotte": len(lotte), "n_scan": len(scans),
                    "header": header}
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
        self.sub_lb.configure(text=" · ".join(sub))
        op.log.info(f"[배송] 불러옴: 송장 {len(sc['waybills'])}, 줄 {len(self.lines)}, 잘못 찍힘 {len(sc['bad'])}, "
                    f"롯데에 없음 {len(sc['unknown'])}")

    def _draw(self):
        self.tree.delete(*self.tree.get_children())
        prev = None
        for i, ln in enumerate(self.lines):
            chk = ("☑" if ln["check"] else "☐") if ln["items"] and ln["kind"] != "done" else ("✔" if ln["kind"] == "done" else "–")
            wb = ln["waybill"] if ln["waybill"] != prev else "〃"
            prev = ln["waybill"]
            order = ln["order"] + (f"  ({ln['bundle'][0]}/{ln['bundle'][1]})" if ln.get("bundle") else "")
            self.tree.insert("", "end", iid=str(i), values=(chk, wb, order, ln["name"], ln["status"],
                                                           len(ln["items"]) or "", ln["note"]),
                             tags=(KIND_TAG.get(ln["kind"], ""),))
        self._count()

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
            if ln["items"] and ln["kind"] != "done":
                ln["check"] = not ln["check"]
                v = list(self.tree.item(iid, "values")); v[0] = "☑" if ln["check"] else "☐"
                self.tree.item(iid, values=v)
        self._count()

    def _set_all(self, on):
        for ln in self.lines:
            if ln["items"] and ln["kind"] != "done":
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
        warn = [ln for ln in sel if ln["kind"] in ("claim", "bundle")]
        msg = f"주문 {len(sel)}건(품목 {sum(len(ln['items']) for ln in sel)}줄)으로 카페24 일괄배송 엑셀을 만들까요?"
        if warn:
            msg += f"\n\n노란·빨간 줄 {len(warn)}건도 체크돼 있습니다. 한 번 더 확인해 주세요."
        if not messagebox.askyesno("일괄배송 엑셀", msg):
            return
        try:
            path, n_o, n_i = S.write_csv(self.lines)
        except Exception as e:
            messagebox.showerror("일괄배송 엑셀", f"만들지 못했습니다 (같은 이름 파일이 열려 있으면 닫아 주세요).\n\n{e}")
            return
        op.log.info(f"[배송] 일괄배송 엑셀: {path} (주문 {n_o}, 품목 {n_i})")
        self._after({ln["order"] for ln in sel}, S.EXCEL_MARK)
        messagebox.showinfo("일괄배송 엑셀", f"만들었습니다: {os.path.basename(str(path))}\n주문 {n_o}건 · 품목 {n_i}줄\n\n"
                                         "카페24 → 배송 준비중 관리 → [송장번호 일괄받기]에서 이 파일을 올려 주세요.\n"
                                         "(올리기 전까지는 다음에 불러올 때 '엑셀 만들었지만 아직 배송준비중'으로 다시 보입니다)")
        op.open_file(os.path.dirname(str(path)))

    def ship_direct(self):
        messagebox.showinfo("카페24에 바로 배송 처리",
                            "이 기능은 마지막 단계에서 켜집니다.\n\n카페24 앱에 '주문 쓰기' 권한을 추가하고 다시 인증해야 "
                            "쓸 수 있습니다. 그전까지는 [카페24 일괄배송 엑셀 만들기]를 써 주세요.")
