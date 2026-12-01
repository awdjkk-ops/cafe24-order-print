# -*- coding: utf-8 -*-
"""통합 창 - '블랙리스트·추가배송' 탭 (웹 도구와 같은 구글 시트를 보고 등록·삭제)"""
import tkinter as tk
from tkinter import ttk, messagebox

import courier as C
import order_print as op
from gui_schedule import hint
import theme as T


def _order_to_fields(o):
    """카페24 주문 → 입력칸 값 (카페24 엑셀과 같은 형식)"""
    r = dict(zip(op.CSV_HEADERS, op.order_csv_rows(o)[0]))
    return {"name": r["수령인"], "zip": r["우편번호"], "address": r["주소"], "tel1": r["전화번호"],
            "tel2": r["핸드폰"], "phone": r["핸드폰"] or r["전화번호"], "message": r["비고"]}


class ListPanel(ttk.LabelFrame):
    """입력칸 + 목록 + 삭제 (블랙리스트·추가배송 공통)"""

    def __init__(self, master, app, title, fields, cols, list_action, add_action, del_action, desc, validate):
        super().__init__(master, text=f" {title} ", padding=10)
        self.app, self.fields_def, self.cols = app, fields, cols
        self.list_action, self.add_action, self.del_action, self.validate = list_action, add_action, del_action, validate
        self.items = []
        self.columnconfigure(0, weight=1); self.rowconfigure(5, weight=1)
        hint(self, desc, row=0, column=0, sticky="w", pady=(0, 6), wrap=520)

        # 주문번호로 채우기
        of = ttk.Frame(self); of.grid(row=1, column=0, sticky="w")
        ttk.Label(of, text="주문번호로 채우기").pack(side="left")
        self.oid = ttk.Entry(of, width=20); self.oid.pack(side="left", padx=6)
        ttk.Button(of, text="불러오기", command=self.load_order).pack(side="left")

        # 입력칸
        ff = ttk.Frame(self); ff.grid(row=2, column=0, sticky="we", pady=(6, 0))
        self.entries = {}
        for i, (key, label, kind) in enumerate(fields):
            r, c = divmod(i, 2)
            ttk.Label(ff, text=label).grid(row=r, column=c * 2, sticky="e", padx=(0 if c == 0 else 12, 4), pady=2)
            if isinstance(kind, list):
                w = ttk.Combobox(ff, values=kind, state="readonly", width=16); w.set(kind[0])
            else:
                w = ttk.Entry(ff, width=kind)
            w.grid(row=r, column=c * 2 + 1, sticky="w", pady=2)
            self.entries[key] = w
        bf = ttk.Frame(self); bf.grid(row=3, column=0, sticky="we", pady=(8, 4))
        ttk.Button(bf, text="등록", style="Accent.TButton", command=self.add).pack(side="left")
        ttk.Button(bf, text="입력칸 비우기", command=self.clear).pack(side="left", padx=6)
        sf = ttk.Frame(self); sf.grid(row=4, column=0, sticky="we", pady=(4, 6))
        ttk.Label(sf, text="찾기").pack(side="left", padx=(0, 4))
        self.filter = ttk.Entry(sf, width=16); self.filter.pack(side="left")
        self.filter.bind("<KeyRelease>", lambda e: self.show())
        ttk.Button(sf, text="선택 삭제", command=self.delete).pack(side="right")
        ttk.Button(sf, text="목록 새로 고침", command=self.load).pack(side="right", padx=6)

        # 목록
        # 목록 틀 크기를 고정해 두고(칸 너비 합만큼 창이 넓어지지 않게) 남는 칸은 가로 스크롤바로 봄
        lf = ttk.Frame(self, width=480, height=380); lf.grid(row=5, column=0, sticky="nsew")
        lf.grid_propagate(False)
        lf.columnconfigure(0, weight=1); lf.rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(lf, columns=[c[0] for c in cols], show="headings", height=12, selectmode="extended")
        for key, label, w in cols:
            # stretch=False → 칸 너비 합이 목록보다 넓으면 아래 가로 스크롤바로 오른쪽을 볼 수 있음
            self.tree.heading(key, text=label); self.tree.column(key, width=w, minwidth=40, anchor="w", stretch=False)
        self.tree.grid(row=0, column=0, sticky="nsew")
        sb = ttk.Scrollbar(lf, orient="vertical", command=self.tree.yview); sb.grid(row=0, column=1, sticky="ns")
        hsb = ttk.Scrollbar(lf, orient="horizontal", command=self.tree.xview); hsb.grid(row=1, column=0, sticky="we")
        self.tree.configure(yscrollcommand=sb.set, xscrollcommand=hsb.set)
        self.tree.bind("<Button-3>", self._menu)
        self.tree.bind("<Double-1>", self._open)
        self.tree.bind("<Return>", self._open)
        self.tree.bind("<Control-c>", lambda e: self._copy_main())
        self.tree.bind("<Control-C>", lambda e: self._copy_main())
        self.tree.bind("<Shift-MouseWheel>", lambda e: self.tree.xview_scroll(-1 if e.delta > 0 else 1, "units"))
        self.tree.tag_configure("black", foreground="#C0392B")
        self.tree.tag_configure("watch", foreground="#1F4E9C")
        self.count_lb = ttk.Label(self, text="", style="Hint.TLabel"); self.count_lb.grid(row=6, column=0, sticky="w", pady=(4, 0))

    @property
    def url(self):
        return (self.app.cfg or {}).get("sheet_api_url", "")

    def load(self):
        if not self.url:
            self.count_lb.configure(text="구글 시트 주소가 없습니다 (관리 탭에서 설정)")
            return

        def done(items):
            self.items = items
            self.show()
        self.app.bg(lambda: C.sheet_call(self.url, self.list_action).get("items", []), done, busy=False)

    def show(self):
        f = self.filter.get().strip()
        self.tree.delete(*self.tree.get_children())
        n = 0
        for it in self.items:
            vals = [str(it.get(k) or "") for k, _, _ in self.cols]
            if f and not any(f in v for v in vals):
                continue
            tag = ("black",) if it.get("level") == "블랙리스트" else ("watch",) if it.get("level") == "경계대상" else ()
            self.tree.insert("", "end", iid=str(it.get("id")), values=vals, tags=tag)
            n += 1
        self.count_lb.configure(text=f"{n}건" + (f" (전체 {len(self.items)}건 중)" if f else ""))

    def clear(self):
        for key, _, kind in self.fields_def:
            w = self.entries[key]
            if isinstance(kind, list):
                w.set(kind[0])
            else:
                w.delete(0, "end")

    def values(self):
        return {k: self.entries[k].get().strip() for k, _, _ in self.fields_def}

    def load_order(self):
        oid = self.oid.get().strip()
        if not oid:
            return

        def done(orders):
            if not orders:
                messagebox.showinfo("주문 불러오기", "주문을 찾지 못했습니다 (주문번호 또는 취소 여부를 확인해 주세요).")
                return
            vals = _order_to_fields(orders[0])
            vals["memo"] = f"{oid} "
            for key, _, kind in self.fields_def:
                if key in vals and not isinstance(kind, list):
                    self.entries[key].delete(0, "end"); self.entries[key].insert(0, vals[key])
        self.app.bg(lambda: op.fetch_orders_by_ids(self.app.cfg, op.get_access_token(self.app.cfg), [oid]),
                    done, "주문 불러오는 중...")

    def add(self):
        v = self.values()
        msg = self.validate(v)
        if msg:
            messagebox.showwarning("입력 확인", msg)
            return
        op._SHEET_CACHE.clear()          # 바뀌었으니 택배 파일 만들 때 새로 받게
        self.app.bg(lambda: C.sheet_call(self.url, self.add_action, retries=1, **v),
                    lambda _: (self.clear(), self.oid.delete(0, "end"), self.load(),
                               self.app.flash("등록했습니다.")), "구글 시트에 등록 중...")

    def delete(self):
        ids = list(self.tree.selection())
        if not ids:
            messagebox.showinfo("삭제", "목록에서 지울 항목을 먼저 골라 주세요.")
            return
        names = [self.tree.item(i, "values")[1 if self.cols[0][0] == "level" else 0] for i in ids]
        self.delete_ids(ids, names)


    # ---------------------------------------------------------------- 복사 · 정보 창 · 수정
    def item(self, iid):
        return next((it for it in self.items if str(it.get("id")) == str(iid)), None)

    def label_of(self, key):
        return next((lb for k, lb, _ in self.fields_def if k == key), key)

    def main_keys(self):
        """한꺼번에 복사할 칸: 이름·주소·휴대폰"""
        phone = "phone" if any(k == "phone" for k, _, _ in self.fields_def) else "tel2"
        return ["name", "address", phone]

    def copy(self, text, what):
        text = str(text or "")
        if not text.strip():
            self.app.flash(f"{what} 칸이 비어 있습니다.")
            return
        self.clipboard_clear(); self.clipboard_append(text); self.update()
        self.app.flash(f"{what} 복사함: {text[:40]}")

    def _copy_main(self, iid=None):
        iid = iid or (self.tree.focus() or (self.tree.selection() or [None])[0])
        it = self.item(iid) if iid else None
        if not it:
            return "break"
        vals = [str(it.get(k) or "").strip() for k in self.main_keys()]
        self.copy("\n".join(v for v in vals if v), "이름·주소·휴대폰")
        return "break"

    def _menu(self, e):
        iid = self.tree.identify_row(e.y)
        if not iid:
            return
        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
        self.tree.focus(iid)
        it = self.item(iid) or {}
        m = tk.Menu(self, tearoff=0, font=T.f(10))
        for key, label, kind in self.fields_def:
            if isinstance(kind, list):
                continue
            v = str(it.get(key) or "").strip()
            m.add_command(label=f"{label} 복사" + (f"  · {v[:18]}" if v else "  (비어 있음)"),
                          command=lambda v=v, lb=label: self.copy(v, lb), state="normal" if v else "disabled")
        m.add_separator()
        m.add_command(label="이름·주소·휴대폰 한꺼번에 복사", command=lambda: self._copy_main(iid))
        m.add_separator()
        m.add_command(label="정보 보기·수정…", command=lambda: InfoDialog(self, it))
        m.add_command(label="삭제", command=self.delete)
        m.tk_popup(e.x_root, e.y_root)

    def _open(self, e=None):
        if e is not None and getattr(e, "y", None) is not None and e.type == tk.EventType.ButtonPress:
            iid = self.tree.identify_row(e.y)
        else:
            iid = self.tree.focus()
        it = self.item(iid) if iid else None
        if it:
            InfoDialog(self, it)
        return "break"

    def update_item(self, old, v, done=None):
        """수정 저장 = 새 줄 등록 → 성공하면 옛 줄 삭제 (등록이 실패하면 옛 줄은 그대로)"""
        op._SHEET_CACHE.clear()

        def work():
            C.sheet_call(self.url, self.add_action, retries=1, **v)
            try:
                C.sheet_call(self.url, self.del_action, retries=1, id=old.get("id"))
            except Exception as ex:
                return f"새 내용은 등록했지만 예전 줄을 지우지 못했습니다. 목록에 두 줄이 보이면 예전 줄을 지워 주세요.\n\n{ex}"
            return ""

        def fin(warn):
            self.load()
            if warn:
                messagebox.showwarning("수정", warn)
            else:
                self.app.flash("수정했습니다.")
            if done:
                done()
        self.app.bg(work, fin, "구글 시트에 수정 저장 중...")

    def delete_ids(self, ids, names):
        if not messagebox.askyesno("삭제", f"{len(ids)}건을 삭제할까요?\n" + "\n".join(names[:10])):
            return False
        op._SHEET_CACHE.clear()

        def work():
            for i in ids:
                C.sheet_call(self.url, self.del_action, retries=1, id=i)
        self.app.bg(work, lambda _: self.load(), "구글 시트에서 삭제 중...")
        return True


class InfoDialog(tk.Toplevel):
    """목록 줄 더블클릭 → 정보 창: 칸마다 [복사], 고쳐서 [수정 저장], [삭제]"""

    def __init__(self, panel, it):
        super().__init__(panel.app)
        self.panel, self.it = panel, it
        self.title(panel.cget("text").strip() + " 정보")
        self.configure(background=T.CARD)
        self.transient(panel.app)
        self.resizable(True, False)
        f = ttk.Frame(self, padding=18); f.pack(fill="both", expand=True)
        f.columnconfigure(1, weight=1)
        ttk.Label(f, text=self.title(), style="Title.TLabel").grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 10))
        self.w, self.orig = {}, {}
        for r, (key, label, kind) in enumerate(panel.fields_def, start=1):
            ttk.Label(f, text=label).grid(row=r, column=0, sticky="e", padx=(0, 8), pady=3)
            val = str(it.get(key) or "")
            self.orig[key] = val
            if isinstance(kind, list):
                w = ttk.Combobox(f, values=kind, state="readonly", width=16)
                w.set(val if val in kind else kind[0])
                w.bind("<<ComboboxSelected>>", lambda e: self.mark())
                w.grid(row=r, column=1, sticky="w", pady=3)
            else:
                w = ttk.Entry(f, width=48)
                w.insert(0, val)
                w.bind("<KeyRelease>", lambda e: self.mark())
                w.grid(row=r, column=1, sticky="we", pady=3)
                ttk.Button(f, text="복사", width=5,
                           command=lambda w=w, lb=label: panel.copy(w.get(), lb)).grid(row=r, column=2, padx=(6, 0), pady=3)
            self.w[key] = w
        n = len(panel.fields_def) + 1
        ttk.Button(f, text="이름·주소·휴대폰 한꺼번에 복사", style="Ghost.TButton",
                   command=self.copy_main).grid(row=n, column=1, sticky="w", pady=(8, 0))
        bf = ttk.Frame(f); bf.grid(row=n + 1, column=0, columnspan=3, sticky="we", pady=(14, 0))
        ttk.Button(bf, text="삭제", command=self.remove).pack(side="left")
        self.save_btn = ttk.Button(bf, text="수정 저장", style="Accent.TButton", command=self.save)
        self.save_btn.pack(side="right")
        ttk.Button(bf, text="닫기", command=self.destroy).pack(side="right", padx=6)
        self.info = ttk.Label(f, text="", style="Hint.TLabel")
        self.info.grid(row=n + 2, column=0, columnspan=3, sticky="w", pady=(6, 0))
        self.bind("<Escape>", lambda e: self.destroy())
        self.mark()
        self.update_idletasks()
        app = panel.app
        x = app.winfo_rootx() + (app.winfo_width() - self.winfo_width()) // 2
        self.geometry(f"+{max(0, x)}+{max(0, app.winfo_rooty() + 90)}")
        self.grab_set()
        self.focus_set()

    def values(self):
        return {k: w.get().strip() for k, w in self.w.items()}

    def changed(self):
        v = self.values()
        return [k for k in v if v[k] != self.orig[k].strip()]

    def mark(self):
        ch = self.changed()
        for k, w in self.w.items():
            if isinstance(w, ttk.Entry) and not isinstance(w, ttk.Combobox):
                w.configure(style="Edited.TEntry" if k in ch else "TEntry")
        self.save_btn.state(["!disabled"] if ch else ["disabled"])
        self.info.configure(text=("고친 칸: " + ", ".join(self.panel.label_of(k) for k in ch)
                                  + " · 저장하면 목록 맨 아래로 옮겨집니다") if ch else "칸 내용을 고치면 [수정 저장]을 누를 수 있습니다.")

    def copy_main(self):
        v = self.values()
        vals = [v.get(k, "") for k in self.panel.main_keys()]
        self.panel.copy("\n".join(x for x in vals if x), "이름·주소·휴대폰")

    def save(self):
        if not self.changed():
            self.destroy(); return
        v = self.values()
        msg = self.panel.validate(v)
        if msg:
            messagebox.showwarning("입력 확인", msg, parent=self)
            return
        self.destroy()
        self.panel.update_item(self.it, v)

    def remove(self):
        name = str(self.it.get("name") or self.it.get("address") or "")
        self.grab_release()
        if self.panel.delete_ids([str(self.it.get("id"))], [name]):
            self.destroy()
        else:
            self.grab_set()


class ListsTab(ttk.Frame):
    def __init__(self, master, app):
        super().__init__(master, padding=12, style="Page.TFrame")
        self.app = app
        self.columnconfigure(0, weight=1, uniform="panel"); self.columnconfigure(1, weight=1, uniform="panel"); self.rowconfigure(0, weight=1)

        def v_black(v):
            if not (v["name"] or v["address"] or v["phone"]):
                return "이름·주소·휴대폰 중 하나 이상 입력해 주세요."
        self.black = ListPanel(
            self, app, "블랙리스트 · 경계대상",
            [("name", "이름", 18), ("phone", "휴대폰", 18), ("address", "주소", 18), ("level", "등급", ["블랙리스트", "경계대상"]),
             ("reason", "사유", 18)],
            [("level", "등급", 80), ("name", "이름", 70), ("address", "주소", 260), ("phone", "휴대폰", 115), ("reason", "사유", 260)],
            "list", "add", "delete",
            "택배 파일을 만들 때 '이름+주소'가 같거나 휴대폰이 같으면 표시됩니다 (블랙리스트=빨강, 경계대상=파랑). "
            "웹 도구와 같은 구글 시트라 어느 쪽에서 등록해도 똑같이 보입니다. 목록 우클릭=복사, 두 번 누르기=정보 보기·수정.", v_black)
        self.black.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        def v_extra(v):
            if not (v["name"] and v["address"]):
                return "이름과 주소는 꼭 입력해 주세요."
        self.extra = ListPanel(
            self, app, "추가배송 (재발송 등)",
            [("name", "이름", 18), ("zip", "우편번호", 18), ("address", "주소", 18), ("tel1", "전화번호1", 18),
             ("tel2", "전화번호2(휴대폰)", 18), ("message", "배송메세지", 18), ("memo", "메모(상품명 칸)", 18)],
            [("name", "이름", 70), ("address", "주소", 260), ("tel2", "휴대폰", 115), ("memo", "메모", 200), ("message", "배송메세지", 200)],
            "listExtra", "addExtra", "deleteExtra",
            "주문 파일에 없는 배송(재발송·교환 등)을 등록하면 다음 택배 파일에 함께 들어가고, 파일을 만든 뒤 자동으로 지워집니다. "
            "메모는 택배 파일의 상품명 칸에 들어갑니다. 목록 우클릭=복사, 두 번 누르기=정보 보기·수정.", v_extra)
        self.extra.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        xf = ttk.Frame(self.extra); xf.grid(row=7, column=0, sticky="we", pady=(10, 0))
        b = ttk.Button(xf, text="추가배송만 택배파일 만들기", style="Ghost.TButton", command=self.make_extra_file)
        b.grid(row=0, column=0, sticky="w")
        hint(xf, "오늘 택배 파일을 이미 만든 뒤에 들어온 추가배송을 따로 보낼 때 씁니다. 지금 목록의 추가배송 전부로 "
                 "롯데택배 엑셀(택배발송_추가배송만_날짜.xlsx)을 만들고, 넣은 건은 구글 시트에서 지웁니다. "
                 "평소처럼 택배 파일을 만들 때 함께 넣는 기능은 그대로입니다.",
             row=1, column=0, sticky="w", pady=(4, 0), wrap=520)
        self.extra_btn = b

    def refresh(self):
        self.black.load()
        self.extra.load()

    def make_extra_file(self):
        """구글 시트의 추가배송만으로 롯데택배 엑셀을 만들고, 넣은 건은 시트에서 지움"""
        if not self.extra.url:
            messagebox.showwarning("추가배송만 택배파일", "구글 시트 주소가 없습니다 (관리 탭에서 설정).")
            return

        def got(data):
            items = data.get("items", [])
            if not items:
                messagebox.showinfo("추가배송만 택배파일", "지금 구글 시트에 추가배송이 없습니다.")
                self.extra.items = []; self.extra.show()
                return
            names = "\n".join(f"· {it.get('name', '')}  {str(it.get('address', ''))[:24]}" for it in items[:12])
            if not messagebox.askyesno("추가배송만 택배파일",
                                       f"추가배송 {len(items)}건으로 롯데택배 엑셀을 만들까요?\n\n{names}"
                                       + ("\n…" if len(items) > 12 else "")
                                       + "\n\n만든 뒤 이 추가배송들은 구글 시트에서 지워집니다 (오늘 택배 파일과 따로 올리세요)."):
                return
            self.app.bg(lambda: op.make_extra_courier(self.app.cfg), done, "추가배송 택배파일 만드는 중...")

        def done(res):
            self.extra.load()
            self.app.courier_tab.refresh()
            if not res["path"]:
                messagebox.showinfo("추가배송만 택배파일", "그사이 추가배송이 모두 지워져서 만들 것이 없습니다.")
                return
            a = res["analysis"]
            msg = f"{res['path'].name}\n\n추가배송 {len(a['rows'])}건으로 택배 파일을 만들고 구글 시트에서 지웠습니다."
            if a["blacklist"]:
                bl = res["texts"].get("블랙리스트·경계대상", "")
                msg += f"\n\n⚠ 블랙리스트·경계대상 {len(a['blacklist'])}건 (파일에 색으로 표시):\n{bl}"
            if a["jeju"]:
                msg += "\n\n제주도: " + ", ".join(r["recipient"] for r in a["jeju"])
            for w in res["warnings"]:
                msg += "\n\n⚠ " + w
            (messagebox.showwarning if res["warnings"] or a["blacklist"] else messagebox.showinfo)(
                "추가배송만 택배파일 완료", msg + "\n\n폴더를 엽니다. 롯데택배 알프스에 올려 주세요.")
            op.open_file(res["path"].parent)
        op._SHEET_CACHE.pop("listExtra", None)
        self.app.bg(lambda: C.sheet_call(self.extra.url, "listExtra"), got, "구글 시트에서 추가배송 확인 중...")
