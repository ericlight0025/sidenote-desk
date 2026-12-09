"""輔助視窗：匯出、待重新定位總覽、檔案搬家後重新連結、標籤管理、備份與還原、快捷鍵。"""
from __future__ import annotations

import os
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, simpledialog, ttk

from . import extras
from .readers import DocumentError
from .store import StoreError, TAG_COLORS, STATUS_RESOLVED
from .ui import T, F, Pill, Link, Segmented, Switch, RoundedGroup, label, themed_entry, round_rect


def _page(master, title: str, geometry: str):
    win = tk.Toplevel(master, background=T["bg"])
    win.title(title)
    win.geometry(geometry)
    return win


def _header(win, title: str, sub: str = ""):
    h = tk.Frame(win, background=T["bg"])
    h.pack(fill="x", padx=18, pady=(14, 6))
    label(h, title, "large").pack(side="left")
    var = tk.StringVar(value=sub)
    tk.Label(h, textvariable=var, font=F["small"], foreground=T["sub"], background=T["bg"]).pack(
        side="left", padx=10, pady=(8, 0))
    h.subtitle = var
    return h


def _tree(parent, cols, height=8):
    box = tk.Frame(parent, background=T["group"], highlightthickness=1, highlightbackground=T["sep"])
    tree = ttk.Treeview(box, columns=[c[0] for c in cols], show="headings", selectmode="browse", height=height)
    for key, title, width in cols:
        tree.heading(key, text=title, anchor="w")
        tree.column(key, width=width, anchor="w", stretch=True)
    sb = ttk.Scrollbar(box, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=sb.set)
    tree.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    return box, tree


def _row(group, text, right_widget_factory=None, sub=None, last=False):
    """iOS 設定列：左邊文字，右邊控制項。"""
    f = tk.Frame(group.inner, background=T["group"])
    f.pack(fill="x")
    inner = tk.Frame(f, background=T["group"])
    inner.pack(fill="x", padx=14, pady=8)
    label(inner, text, "body").pack(side="left")
    if sub:
        label(inner, sub, "sub").pack(side="left", padx=8)
    w = right_widget_factory(inner) if right_widget_factory else None
    if w is not None:
        w.pack(side="right")
    if not last:
        tk.Frame(f, height=1, background=T["sep"]).pack(fill="x", padx=(14, 0))
    return w


# ====================================================================== ③ 匯出

class ExportDialog(tk.Toplevel):
    def __init__(self, master, views):
        super().__init__(master, background=T["bg"])
        self.title("匯出")
        self.geometry("480x420")
        self.transient(master)
        self.views = list(views)
        _header(self, "匯出", f"目前篩選出的 {len(self.views)} 則")
        self.fmt = tk.StringVar(value="csv")
        Segmented(self, [("csv", "CSV（Excel 可開）"), ("html", "HTML 報告")], self.fmt, width=440).pack(
            fill="x", padx=18, pady=(4, 12))
        g = RoundedGroup(self)
        g.pack(fill="x", padx=18)
        self.include_resolved = tk.BooleanVar(value=True)
        self.include_excerpt = tk.BooleanVar(value=True)
        self.include_path = tk.BooleanVar(value=True)
        _row(g, "包含已解決", lambda p: Switch(p, self.include_resolved, bg=T["group"]))
        _row(g, "包含原文摘錄", lambda p: Switch(p, self.include_excerpt, bg=T["group"]))
        _row(g, "包含完整路徑", lambda p: Switch(p, self.include_path, bg=T["group"]), last=True)
        label(self, "欄位：檔名、類別、目前位置、留言、標籤、處理狀態、定位狀態、建立時間", "sub",
              wraplength=440, justify="left").pack(anchor="w", padx=22, pady=10)
        btns = tk.Frame(self, background=T["bg"])
        btns.pack(fill="x", padx=18, pady=8)
        Pill(btns, "匯出…", self.do_export).pack(side="right")
        Pill(btns, "取消", self.destroy, kind="plain").pack(side="right", padx=8)
        self.bind("<Escape>", lambda e: self.destroy())

    def selected_views(self):
        return [v for v in self.views
                if self.include_resolved.get() or v.annotation.status != STATUS_RESOLVED]

    def export_to(self, path: str) -> int:
        views = self.selected_views()
        if self.fmt.get() == "html":
            return extras.export_html(path, views, self.include_excerpt.get(), self.include_path.get())
        return extras.export_csv(path, views, self.include_excerpt.get(), self.include_path.get())

    def do_export(self):
        ext = ".html" if self.fmt.get() == "html" else ".csv"
        path = filedialog.asksaveasfilename(
            parent=self, title="匯出註記", defaultextension=ext,
            initialfile=f"註記_{datetime.now():%Y%m%d_%H%M}{ext}",
            filetypes=[("HTML 報告", "*.html")] if ext == ".html" else [("CSV（Excel 可開）", "*.csv")])
        if not path:
            return
        try:
            n = self.export_to(path)
        except OSError as exc:
            messagebox.showerror("匯出失敗", f"無法寫入：{path}\n原因：{exc}", parent=self)
            return
        from .gui import open_with_default
        if messagebox.askyesno("匯出完成", f"已匯出 {n} 則到：\n{path}\n\n要現在開啟嗎？", parent=self):
            open_with_default(path)
        self.destroy()


# ====================================================================== ⑨ 待重新定位總覽

class OrphanWindow(tk.Toplevel):
    COLS = (("comment", "留言", 220), ("file", "檔名", 130), ("orig", "原位置", 110))

    def __init__(self, app):
        super().__init__(app.root, background=T["bg"])
        self.app = app
        self.title("待重新定位")
        self.geometry("1040x600")
        self.minsize(820, 480)
        self.header = _header(self, "待重新定位")
        Link(self.header, "重新整理", self.refresh).pack(side="right")
        label(self, "逐一處理：左邊選一則，右邊會列出最可能的新位置。↑↓ 換一則，Enter 綁定到建議位置。", "sub").pack(
            anchor="w", padx=20, pady=(0, 8))
        body = tk.Frame(self, background=T["bg"])
        body.pack(fill="both", expand=True, padx=18, pady=(0, 14))
        box, self.tree = _tree(body, self.COLS, height=14)
        box.pack(side="left", fill="both", expand=True)
        self.detail = tk.Frame(body, background=T["bg"], width=460)
        self.detail.pack(side="left", fill="both", padx=(14, 0))
        self.detail.pack_propagate(False)
        self.rows: dict[str, tuple] = {}
        self._docs: dict[str, tuple] = {}
        self.current = None       # (ann, path, exists, view)
        self.suggestion = None
        self.tree.bind("<<TreeviewSelect>>", lambda e: self.show_detail())
        self.tree.bind("<Return>", lambda e: (self.bind_suggestion(), "break")[1])
        self.bind("<Escape>", lambda e: self.destroy())
        self.refresh()

    def refresh(self):
        sel_id = self.current[0].id if self.current else None
        self._docs.clear()
        self.tree.delete(*self.tree.get_children())
        self.rows = {}
        items = self.app.service.orphan_views()
        for view, exists in items:
            ann = view.annotation
            path = ann.doc_path or ann.doc_key
            iid = self.tree.insert("", "end", values=(
                ann.comment.replace("\n", " ")[:60], os.path.basename(path),
                ("檔案不存在" if not exists else view.original_location or "")))
            self.rows[iid] = (ann, path, exists, view)
        self.header.subtitle.set(f"{len(items)} 則")
        target = next((i for i, r in self.rows.items() if r[0].id == sel_id), None) or \
            next(iter(self.rows), None)
        if target:
            self.tree.selection_set(target)
            self.tree.focus(target)
            self.tree.see(target)
        self.show_detail()

    def _loaded(self, ann, path):
        if ann.doc_key not in self._docs:
            try:
                self._docs[ann.doc_key] = (self.app.service.load_for(ann), None)
            except DocumentError as exc:
                self._docs[ann.doc_key] = (None, str(exc))
        return self._docs[ann.doc_key]

    def show_detail(self):
        for w in self.detail.winfo_children():
            w.destroy()
        sel = self.tree.selection()
        self.current = self.rows.get(sel[0]) if sel else None
        self.suggestion = None
        d = self.detail
        if not self.current:
            label(d, "🎉 沒有待重新定位的註記", "bold").pack(pady=40)
            return
        ann, path, exists, view = self.current
        g = RoundedGroup(d, pad=12)
        g.pack(fill="x")
        b = g.inner
        label(b, ann.comment, "bold", anchor="w", justify="left", wraplength=420).pack(fill="x")
        label(b, os.path.basename(path) + (f" · 原{view.original_location}" if view.original_location else ""),
              "sub").pack(anchor="w", pady=(4, 0))
        label(b, "原文", "sub").pack(anchor="w", pady=(10, 0))
        tk.Label(b, text=ann.original_excerpt[:300], font=F["code_small"], foreground=T["text"],
                 background=T["fill"], anchor="w", justify="left", wraplength=410, padx=8, pady=6).pack(fill="x")
        if view.resolution.reason and exists:
            label(b, view.resolution.reason, "small", color=T["red"], anchor="w", justify="left",
                  wraplength=420).pack(fill="x", pady=(6, 0))
        g2 = RoundedGroup(d, pad=12)
        g2.pack(fill="x", pady=(12, 0))
        b2 = g2.inner
        btns = tk.Frame(d, background=T["bg"])
        btns.pack(fill="x", pady=(12, 0))
        if not exists:
            label(b2, "檔案不存在", "bold", color=T["red"]).pack(anchor="w")
            label(b2, "檔案可能搬家或改名了。用「檔案搬家後重新連結」把整份文件的註記搬到新路徑。", "small",
                  wraplength=420, justify="left").pack(anchor="w", pady=(4, 0))
            Pill(btns, "檔案搬家後重新連結…", lambda: self.app.show_relink(path)).pack(side="left")
            Pill(btns, "刪除", self.delete_current, kind="danger").pack(side="right")
            return
        loaded, err = self._loaded(ann, path)
        if loaded is None:
            label(b2, f"文件無法讀取：{err}", "small", color=T["red"], wraplength=420, justify="left").pack(anchor="w")
        else:
            self.suggestion = extras.suggest(ann.anchor, loaded.doc)
            if self.suggestion:
                s = self.suggestion
                label(b2, f"建議位置：{s.label}", "bold", color=T["blue"]).pack(anchor="w")
                label(b2, f"相似度 {round(s.score * 100)}%", "sub").pack(anchor="w", pady=(2, 6))
                tk.Label(b2, text=s.excerpt[:300], font=F["code_small"], foreground=T["text"], background=T["fill"],
                         anchor="w", justify="left", wraplength=410, padx=8, pady=6).pack(fill="x")
            else:
                label(b2, "找不到夠像的位置", "bold").pack(anchor="w")
                label(b2, "請按「在主視窗開啟」，在左側手動選取後按「綁定到主視窗目前選取」。", "small",
                      wraplength=420, justify="left").pack(anchor="w", pady=(4, 0))
        p1 = Pill(btns, "綁定到建議位置", self.bind_suggestion)
        p1.pack(side="left")
        p1.set_enabled(self.suggestion is not None)
        Pill(btns, "在主視窗開啟", self.open_in_main, kind="plain").pack(side="left", padx=8)
        btns2 = tk.Frame(d, background=T["bg"])
        btns2.pack(fill="x", pady=(8, 0))
        Pill(btns2, "綁定到主視窗目前選取", self.bind_main_selection, kind="success").pack(side="left")
        Pill(btns2, "刪除", self.delete_current, kind="danger").pack(side="right")

    def _after_change(self):
        self.app.data_changed()
        self.refresh()

    def bind_suggestion(self):
        if not self.current or not self.suggestion:
            return False
        ann, path, _, _ = self.current
        loaded, _ = self._loaded(ann, path)
        try:
            self.app.service.rebind_to(ann, self.suggestion.selection, loaded)
        except (StoreError, ValueError) as exc:
            messagebox.showerror("綁定失敗", str(exc), parent=self)
            return False
        self._advance()
        return True

    def _advance(self):
        """處理完一則後跳到下一則。"""
        ids = list(self.rows)
        sel = self.tree.selection()
        nxt = None
        if sel and sel[0] in ids:
            i = ids.index(sel[0])
            nxt = (ids[i + 1:] + ids[:i])[:1]
        self.current = None
        next_ann = self.rows[nxt[0]][0].id if nxt else None
        self.app.data_changed()
        self.refresh()
        if next_ann:
            target = next((i for i, r in self.rows.items() if r[0].id == next_ann), None)
            if target:
                self.tree.selection_set(target)

    def open_in_main(self):
        if not self.current:
            return
        ann, path, _, _ = self.current
        if self.app.service.doc_key != ann.doc_key or self.app.service.loaded is None:
            if not self.app.open_path(path):
                return
        self.app.selected_card = ann.id
        self.app.refresh_cards()
        if self.suggestion and self.app.viewer:
            self.app.viewer.set_selection(self.suggestion.selection)
            self.app.viewer.highlight(self.suggestion.selection)
        self.app.bring_to_front()

    def bind_main_selection(self):
        if not self.current:
            return
        ann, path, _, _ = self.current
        app = self.app
        if app.service.doc_key != ann.doc_key or app.service.loaded is None or not app.viewer:
            messagebox.showinfo("綁定到主視窗目前選取", "請先按「在主視窗開啟」，在左側選好新位置再按這個按鈕。",
                                parent=self)
            return
        sel = app.viewer.get_selection()
        if sel is None:
            messagebox.showinfo("綁定到主視窗目前選取", "主視窗左側還沒有選取內容。", parent=self)
            return
        try:
            app.service.rebind_to(ann, sel, app.service.loaded)
        except (StoreError, ValueError) as exc:
            messagebox.showerror("綁定失敗", str(exc), parent=self)
            return
        self._advance()

    def delete_current(self):
        if not self.current:
            return
        ann = self.current[0]
        if not messagebox.askyesno("刪除註記", f"確定要刪除「{ann.comment[:40]}」嗎？\n刪除前會自動備份。", parent=self):
            return
        try:
            self.app.service.delete_any(ann)
        except StoreError as exc:
            messagebox.showerror("刪除失敗", str(exc), parent=self)
            return
        self._advance()


# ====================================================================== ⑤ 檔案搬家後重新連結

class RelinkWindow(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root, background=T["bg"])
        self.app = app
        self.store = app.service.store
        self.title("檔案搬家後重新連結")
        self.geometry("980x700")
        self.minsize(820, 600)
        self.header = _header(self, "檔案搬家後重新連結")
        label(self, "找不到原檔的文件列在下面。選一份，填新資料夾後按「預覽」；同一個資料夾裡的其他文件會一起搬。", "sub").pack(
            anchor="w", padx=20, pady=(0, 8))
        box, self.missing = _tree(self, (("file", "檔名", 160), ("path", "原路徑", 520), ("notes", "註記", 60)), 4)
        box.pack(fill="x", padx=18)
        self.missing.bind("<<TreeviewSelect>>", lambda e: self._on_pick())
        g = RoundedGroup(self)
        g.pack(fill="x", padx=18, pady=12)
        self.old_var, self.new_var = tk.StringVar(), tk.StringVar()

        def field(p, var, browse):
            f = tk.Frame(p, background=T["group"])
            themed_entry(f, textvariable=var, width=60, highlightthickness=0, background=T["group"]).pack(side="left")
            if browse:
                Link(f, "選擇…", browse, bg=T["group"], font=F["ui"]).pack(side="left", padx=6)
            return f

        _row(g, "舊資料夾", lambda p: field(p, self.old_var, None))
        _row(g, "新資料夾", lambda p: field(p, self.new_var, self._browse_new), last=True)
        btns = tk.Frame(self, background=T["bg"])
        btns.pack(fill="x", padx=18)
        Pill(btns, "預覽", self.preview, kind="plain").pack(side="left")
        Pill(btns, "指定單一檔案…", self.pick_single, kind="plain").pack(side="left", padx=8)
        label(self, "預覽（先比對相同相對路徑，對不到再找同檔名）", "sub").pack(anchor="w", padx=20, pady=(12, 4))
        box2, self.plan_tree = _tree(self, (("file", "檔名", 160), ("new", "新位置", 480), ("notes", "註記", 60),
                                            ("how", "比對方式", 160)), 4)
        box2.pack(fill="both", expand=True, padx=18)
        self.plan_tree.tag_configure("bad", foreground=T["orange"])
        bottom = tk.Frame(self, background=T["bg"])
        bottom.pack(fill="x", padx=18, pady=12)
        self.go = Pill(bottom, "搬移註記", self.apply)
        self.go.pack(side="left")
        self.go.set_enabled(False)
        label(bottom, "搬移前會自動備份", "sub").pack(side="left", padx=10)
        self.plan: list[dict] = []
        self.bind("<Escape>", lambda e: self.destroy())
        self.refresh()

    def refresh(self):
        self.missing.delete(*self.missing.get_children())
        self._missing = {}
        docs = [d for d in self.store.documents() if not d["exists"]]
        for d in docs:
            iid = self.missing.insert("", "end", values=(os.path.basename(d["path"]), d["path"], d["notes"]))
            self._missing[iid] = d
        self.header.subtitle.set(f"{len(docs)} 份文件找不到")

    def preselect(self, path: str):
        for iid, d in self._missing.items():
            if os.path.normcase(d["path"]) == os.path.normcase(path):
                self.missing.selection_set(iid)
                self.missing.see(iid)
                self._on_pick()
                return

    def _on_pick(self):
        sel = self.missing.selection()
        if sel:
            self.old_var.set(os.path.dirname(self._missing[sel[0]]["path"]))

    def _browse_new(self):
        d = filedialog.askdirectory(parent=self, title="選擇新資料夾")
        if d:
            self.new_var.set(d)
            if self.old_var.get():
                self.preview()

    def preview(self):
        old, new = self.old_var.get().strip(), self.new_var.get().strip()
        if not old or not new:
            messagebox.showinfo("預覽", "請先選一份找不到的文件（或填舊資料夾），再選新資料夾。", parent=self)
            return
        if not os.path.isdir(new):
            messagebox.showinfo("預覽", f"新資料夾不存在：\n{new}", parent=self)
            return
        self.plan = self.store.plan_relink(old, new)
        self.plan_tree.delete(*self.plan_tree.get_children())
        ok = 0
        for p in self.plan:
            good = p["new"] is not None
            ok += p["notes"] if good else 0
            self.plan_tree.insert("", "end", tags=() if good else ("bad",), values=(
                ("✓ " if good else "⚠ ") + os.path.basename(p["old"]), p["new"] or "—", p["notes"], p["how"]))
        self.go.set_text(f"搬移 {ok} 則註記")
        self.go.set_enabled(ok > 0)

    def apply(self):
        moves = [(p["key"], p["new"]) for p in self.plan if p["new"]]
        if not moves:
            return
        try:
            n = self.store.relink(moves)
        except StoreError as exc:
            messagebox.showerror("搬移失敗", str(exc), parent=self)
            return
        messagebox.showinfo("完成", f"已把 {n} 則註記搬到新位置。", parent=self)
        self.plan = []
        self.plan_tree.delete(*self.plan_tree.get_children())
        self.go.set_enabled(False)
        self.app.data_changed()
        self.refresh()

    def pick_single(self):
        sel = self.missing.selection()
        if not sel:
            messagebox.showinfo("指定單一檔案", "請先在上面選一份找不到的文件。", parent=self)
            return
        d = self._missing[sel[0]]
        new = filedialog.askopenfilename(parent=self, title=f"「{os.path.basename(d['path'])}」現在在哪裡？")
        if not new:
            return
        try:
            n = self.store.relink([(d["key"], new)])
        except StoreError as exc:
            messagebox.showerror("搬移失敗", str(exc), parent=self)
            return
        messagebox.showinfo("完成", f"已把 {n} 則註記連結到：\n{new}", parent=self)
        self.app.data_changed()
        self.refresh()


# ====================================================================== ⑥ 標籤管理

class TagManagerWindow(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root, background=T["bg"])
        self.app = app
        self.store = app.service.store
        self.title("標籤管理")
        self.geometry("560x620")
        self.header = _header(self, "標籤管理")
        Link(self.header, "完成", self.destroy, font=F["body_b"]).pack(side="right")
        label(self, "點圓點換顏色；改成已存在的名稱就等於合併。改動前會自動備份。", "sub").pack(
            anchor="w", padx=20, pady=(0, 8))
        from .gui import ScrollFrame
        self.scroll = ScrollFrame(self)
        self.scroll.pack(fill="both", expand=True, padx=18, pady=(0, 14))
        self.bind("<Escape>", lambda e: self.destroy())
        self.refresh()

    def refresh(self):
        inner = self.scroll.inner
        for w in inner.winfo_children():
            w.destroy()
        counts = self.store.tag_counts()
        tags = self.store.all_tags()
        self.header.subtitle.set(f"{len(counts)} 個標籤")
        g = RoundedGroup(inner)
        g.pack(fill="x", padx=(0, 6))
        for i, t in enumerate(tags):
            f = tk.Frame(g.inner, background=T["group"])
            f.pack(fill="x")
            row = tk.Frame(f, background=T["group"])
            row.pack(fill="x", padx=14, pady=9)
            color = self.store.tag_color(t)
            dot = tk.Canvas(row, width=20, height=20, highlightthickness=0, background=T["group"], cursor="hand2")
            if color:
                dot.create_oval(2, 2, 18, 18, fill=color, outline="")
            else:
                dot.create_oval(2, 2, 18, 18, fill="", outline=T["sub"], dash=(2, 2))
            dot.pack(side="left")
            dot.bind("<Button-1>", lambda e, t=t, d=dot: self.pick_color(t, d))
            label(row, t, "body").pack(side="left", padx=10)
            Link(row, "合併到…", lambda t=t, r=row: self.merge_menu(t, r), font=F["ui"],
                 bg=T["group"]).pack(side="right")
            Link(row, "改名", lambda t=t: self.rename(t), font=F["ui"], bg=T["group"]).pack(side="right", padx=12)
            label(row, f"{counts.get(t, 0)} 則", "sub").pack(side="right", padx=6)
            if i < len(tags) - 1:
                tk.Frame(f, height=1, background=T["sep"]).pack(fill="x", padx=(44, 0))

    def pick_color(self, tag, widget):
        m = tk.Menu(self, tearoff=False)
        names = ["橘", "紅", "紫", "藍", "綠", "青", "粉紅", "灰"]
        for name, c in zip(names, TAG_COLORS):
            m.add_command(label=f"● {name}", foreground=c, command=lambda c=c: self.set_color(tag, c))
        m.add_separator()
        m.add_command(label="不設顏色", command=lambda: self.set_color(tag, None))
        try:
            m.tk_popup(widget.winfo_rootx(), widget.winfo_rooty() + widget.winfo_height())
        finally:
            m.grab_release()

    def set_color(self, tag, color):
        try:
            self.store.set_tag_color(tag, color)
        except StoreError as exc:
            messagebox.showerror("儲存失敗", str(exc), parent=self)
        self.app.data_changed()
        self.refresh()

    def rename(self, tag):
        new = simpledialog.askstring("改名", f"把「{tag}」改成：", initialvalue=tag, parent=self)
        if not new or new.strip() == tag:
            return
        exists = any(t.casefold() == new.strip().casefold() for t in self.store.tag_counts() if t != tag)
        if exists and not messagebox.askyesno("合併標籤", f"「{new.strip()}」已經存在，要把「{tag}」合併進去嗎？",
                                              parent=self):
            return
        self._do_rename(tag, new.strip())

    def merge_menu(self, tag, widget):
        others = [t for t in self.store.all_tags() if t != tag]
        m = tk.Menu(self, tearoff=False)
        for t in others:
            m.add_command(label=t, command=lambda t=t: messagebox.askyesno(
                "合併標籤", f"把「{tag}」合併到「{t}」？", parent=self) and self._do_rename(tag, t))
        try:
            m.tk_popup(widget.winfo_rootx() + widget.winfo_width() - 120, widget.winfo_rooty() + widget.winfo_height())
        finally:
            m.grab_release()

    def _do_rename(self, old, new):
        try:
            n = self.store.rename_tag(old, new)
        except StoreError as exc:
            messagebox.showerror("改名失敗", str(exc), parent=self)
            return False
        self.app.status_var.set(f"標籤「{old}」→「{new}」，共 {n} 則")
        self.app.data_changed()
        self.refresh()
        return True


# ====================================================================== ④ 備份與還原

class BackupWindow(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root, background=T["bg"])
        self.app = app
        self.store = app.service.store
        self.title("備份與還原")
        self.geometry("640x620")
        self.header = _header(self, "備份與還原")
        g = RoundedGroup(self)
        g.pack(fill="x", padx=18, pady=(4, 6))
        self.enabled = tk.BooleanVar(value=app.settings["backup_enabled"])
        self.keep = tk.IntVar(value=app.settings["backup_keep"])
        _row(g, "自動備份", lambda p: Switch(p, self.enabled, command=self._save, bg=T["group"]))

        def spin(p):
            s = ttk.Spinbox(p, from_=3, to=200, width=5, textvariable=self.keep, command=self._save)
            s.bind("<FocusOut>", lambda e: self._save())
            return s

        _row(g, "保留份數", spin, last=True)
        label(self, "每次開啟工具，以及刪除、搬移、改標籤、還原之前，各自動存一份（內容沒變就不重複存）。", "sub",
              wraplength=600, justify="left").pack(anchor="w", padx=22, pady=(0, 10))
        box, self.tree = _tree(self, (("time", "時間", 170), ("reason", "原因", 140), ("notes", "註記數", 90)), 10)
        box.pack(fill="both", expand=True, padx=18)
        btns = tk.Frame(self, background=T["bg"])
        btns.pack(fill="x", padx=18, pady=12)
        Pill(btns, "還原所選", self.restore, kind="danger").pack(side="right")
        Pill(btns, "立即備份", self.backup_now, kind="plain").pack(side="left")
        Pill(btns, "開啟備份資料夾", self.open_dir, kind="plain").pack(side="left", padx=8)
        label(self, "還原前會先把目前的狀態再備份一份，還原也能反悔。", "sub").pack(anchor="w", padx=22, pady=(0, 12))
        self.bind("<Escape>", lambda e: self.destroy())
        self.refresh()

    def _save(self):
        try:
            keep = int(self.keep.get())
        except (tk.TclError, ValueError):
            keep = self.app.settings["backup_keep"]
        self.app.settings["backup_keep"] = max(3, min(keep, 200))
        self.app.settings["backup_enabled"] = bool(self.enabled.get())
        self.app.save_settings()

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        self._items = {}
        items = self.store.list_backups()
        today = datetime.now().date()
        for b in items:
            t = b["time"]
            when = (f"今天 {t:%H:%M:%S}" if t.date() == today else f"{t:%Y-%m-%d %H:%M:%S}")
            iid = self.tree.insert("", "end", values=(when, b["reason"], "檔案損毀" if b["notes"] is None
                                                      else f"{b['notes']:,} 則"))
            self._items[iid] = b
        self.header.subtitle.set(f"{len(items)} 份 · 保留最近 {self.store.backup_keep} 份")

    def backup_now(self):
        enabled = self.store.backup_enabled
        self.store.backup_enabled = True
        try:
            if self.store.backup("手動") is None:
                messagebox.showinfo("立即備份", "目前還沒有註記檔可以備份。", parent=self)
        except StoreError as exc:
            messagebox.showerror("備份失敗", str(exc), parent=self)
        finally:
            self.store.backup_enabled = enabled
        self.refresh()

    def restore(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("還原", "請先選一份備份。", parent=self)
            return
        b = self._items[sel[0]]
        if b["notes"] is None:
            messagebox.showerror("還原", "這份備份已損毀，無法還原。", parent=self)
            return
        if not self.app.resolve_unsaved("還原備份"):
            return
        if not messagebox.askyesno("還原備份", f"要用 {b['time']:%Y-%m-%d %H:%M:%S} 的備份（{b['notes']:,} 則）"
                                   "取代目前的註記嗎？\n\n目前的狀態會先另存一份備份。", parent=self):
            return
        try:
            self.store.restore(b["path"])
        except StoreError as exc:
            messagebox.showerror("還原失敗", str(exc), parent=self)
            return
        self.app.data_changed()
        self.refresh()
        messagebox.showinfo("還原完成", "已還原。", parent=self)

    def open_dir(self):
        from .gui import open_folder
        os.makedirs(self.store.backup_dir, exist_ok=True)
        open_folder(os.path.join(self.store.backup_dir, "."))


# ====================================================================== ⑧ 快捷鍵

SHORTCUTS = [("新增註解", "Ctrl+Alt+M"), ("搜尋註記", "Ctrl+F"), ("下一則／上一則註記", "F3 / Shift+F3"),
             ("全部註記", "Ctrl+Shift+A"), ("開啟文件", "Ctrl+O"), ("重新載入", "F5"),
             ("標為已解決／重新開啟", "Ctrl+Enter"), ("切換深色模式", "Ctrl+Shift+D"), ("複製位置", "Ctrl+Shift+C"),
             ("留言視窗：儲存／取消", "Ctrl+Enter / Esc")]


class ShortcutsWindow(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root, background=T["bg"])
        self.title("鍵盤快捷鍵")
        self.geometry("460x560")
        _header(self, "鍵盤快捷鍵")
        g = RoundedGroup(self)
        g.pack(fill="x", padx=18, pady=6)
        for i, (name, keys) in enumerate(SHORTCUTS):
            _row(g, name, lambda p, k=keys: label(p, k, "ui", color=T["sub"], bg=T["group"]),
                 last=i == len(SHORTCUTS) - 1)
        self.bind("<Escape>", lambda e: self.destroy())
