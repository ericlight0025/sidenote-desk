"""Tkinter 畫面：左側唯讀正文／Excel 格線，右側註記清單，選取後開浮動小視窗寫旁註。"""
from __future__ import annotations

import argparse
import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from . import anchoring
from .anchoring import CellSelection, TextSelection, SelectionError, find_text_near_line
from . import instance
from .readers import FlowDocument, WorkbookDocument, DocumentError, NeedEncodingError, cell_name, num_to_col
from .service import AnnotationService
from .store import (AnnotationStore, StoreError, STATUS_RESOLVED, default_data_dir, normalize_path,
                    load_settings, save_settings)
from . import extras
from . import __version__
from .ui import (T, F, IS_WINDOWS, set_theme, init_fonts, style_ttk, Pill, Link, Segmented, Switch, SearchField,
                 RoundedGroup, round_rect, chip, themed_text, label, separator)

CARD_PAGE = 100            # 右側一次畫出的卡片數

FILE_TYPES = [
    ("支援的文件", "*.docx *.xlsx *.java *.txt *.sql"),
    ("Word 文件", "*.docx"), ("Excel 活頁簿", "*.xlsx"),
    ("Java 原始碼", "*.java"), ("文字檔", "*.txt"), ("SQL", "*.sql"),
    ("所有檔案", "*.*"),
]


# ====================================================================== 左側：唯讀正文

class TextViewer(ttk.Frame):
    def __init__(self, master, doc: FlowDocument, on_annotation_click):
        super().__init__(master, style="Group.TFrame")
        self.doc = doc
        self.on_annotation_click = on_annotation_click
        wrap = "word" if doc.kind == "docx" else "none"
        font = F["doc"] if doc.kind == "docx" else F["code"]
        self.text = tk.Text(self, wrap=wrap, font=font, undo=False, exportselection=False,
                            background=T["group"], foreground=T["text"], insertbackground=T["text"],
                            selectbackground=T["text_sel"], selectforeground=T["text_sel_fg"],
                            inactiveselectbackground=T["text_sel"], padx=10, pady=10, relief="flat", bd=0,
                            highlightthickness=0, spacing1=2, spacing3=2)
        ys = ttk.Scrollbar(self, orient="vertical", command=self.text.yview)
        xs = ttk.Scrollbar(self, orient="horizontal", command=self.text.xview)
        self._ys = ys

        def on_yscroll(first, last):
            ys.set(first, last)
            self.redraw_gutter()

        self.text.configure(yscrollcommand=on_yscroll, xscrollcommand=xs.set)
        # 純文字／程式檔左側顯示行號（Word 以段落呈現，不顯示行號）
        self.gutter = None
        if doc.kind == "text":
            width = 26 + 9 * len(str(len(doc.blocks)))
            self.gutter = tk.Canvas(self, width=width, background=T["group"], highlightthickness=0)
            self.gutter.grid(row=0, column=0, sticky="ns")
            self.text.bind("<Configure>", lambda e: self.redraw_gutter(), add="+")
        self.text.grid(row=0, column=1, sticky="nsew")
        ys.grid(row=0, column=2, sticky="ns")
        xs.grid(row=1, column=1, sticky="ew")
        self.rowconfigure(0, weight=1)
        self.columnconfigure(1, weight=1)
        self.text.insert("1.0", doc.text)
        self.text.configure(state="disabled")  # 唯讀：仍可反白與複製
        self.text.tag_configure("ann", background=T["ann"])
        self.text.tag_configure("pending", background=T["pending"])
        self.text.tag_configure("focus", background=T["focus"])
        self._ann_lines: dict[int, bool] = {}
        self.text.tag_raise("sel")
        self._ann_ranges: list[tuple[int, int, str]] = []

    def redraw_gutter(self):
        if not self.gutter:
            return
        g = self.gutter
        g.delete("all")
        w = int(g.cget("width"))
        idx = self.text.index("@0,0")
        while True:
            info = self.text.dlineinfo(idx)
            if info is None:
                break
            line = idx.split(".")[0]
            y = info[1] + info[3] / 2
            mark = self._ann_lines.get(int(line))
            g.create_text(w - 8, y, text=line, anchor="e", fill=T["text"] if mark else T["gutter_fg"],
                          font=(F["mono"], 9), tags="num")
            if mark is not None:  # 有註記的行：小圓點（藍＝目前選中，橘＝其他）
                g.create_oval(6, y - 3.5, 13, y + 3.5, fill=T["blue"] if mark else T["orange"], outline="",
                              tags="dot")
            nxt = self.text.index(f"{idx}+1line")
            if nxt == idx:
                break
            idx = nxt

    def _idx(self, offset: int) -> str:
        """字元位移 → Tk 的「行.欄」索引。直接用區塊表換算（"1.0 + N chars" 在大檔會很慢）。"""
        blocks = self.doc.blocks
        if not blocks:
            return f"1.0 + {offset} chars"
        i = self.doc.block_index_at(offset)
        return f"{i + 1}.{offset - blocks[i].start}"

    def _offset(self, index: str) -> int:
        n = self.text.count("1.0", index, "chars")
        return int(n[0]) if n else 0

    def get_selection(self) -> TextSelection | None:
        try:
            first, last = self.text.index("sel.first"), self.text.index("sel.last")
        except tk.TclError:
            return None
        s, e = self._offset(first), self._offset(last)
        return TextSelection(s, e) if e > s else None

    def set_selection(self, sel: TextSelection) -> None:
        self.text.tag_remove("sel", "1.0", "end")
        self.text.tag_add("sel", self._idx(sel.start), self._idx(sel.end))

    def mark_pending(self, sel: TextSelection | None) -> None:
        self.text.tag_remove("pending", "1.0", "end")
        if sel:
            self.text.tag_add("pending", self._idx(sel.start), self._idx(sel.end))

    def show_annotations(self, items: list[tuple[str, TextSelection]]) -> None:
        """所有註記共用一個 tag（上萬則也不會拖慢）；雙擊時再依位置找出是哪一則。"""
        self.text.tag_remove("ann", "1.0", "end")
        self._ann_ranges = sorted((sel.start, sel.end, ann_id) for ann_id, sel in items)
        args = []
        for start, end, _ in self._ann_ranges:
            args += [self._idx(start), self._idx(end)]
        for k in range(0, len(args), 2000):  # 一次呼叫加入多段範圍
            self.text.tag_add("ann", *args[k:k + 2000])
        if not getattr(self, "_ann_bound", False):
            self.text.tag_bind("ann", "<Double-Button-1>", self._on_ann_double)
            self._ann_bound = True
        for t in ("pending", "focus", "sel"):
            self.text.tag_raise(t)
        self._ann_lines = {}
        for start, end, _ in self._ann_ranges:
            for ln in range(self.doc.block_index_at(start) + 1, self.doc.block_index_at(max(start, end - 1)) + 2):
                self._ann_lines.setdefault(ln, False)
        self._mark_focus_lines()

    def _mark_focus_lines(self):
        sel = getattr(self, "_focus_sel", None)
        for k in self._ann_lines:
            self._ann_lines[k] = False
        if sel is not None:
            for ln in range(self.doc.block_index_at(sel.start) + 1,
                            self.doc.block_index_at(max(sel.start, sel.end - 1)) + 2):
                if ln in self._ann_lines:
                    self._ann_lines[ln] = True
        self.redraw_gutter()

    def _on_ann_double(self, event):
        off = self._offset(self.text.index(f"@{event.x},{event.y}"))
        hits = [r for r in self._ann_ranges if r[0] <= off < r[1]]
        if hits:
            self.on_annotation_click(min(hits, key=lambda r: r[1] - r[0])[2])  # 重疊時取最短的那則

    def highlight(self, sel: TextSelection | None) -> None:
        self.text.tag_remove("focus", "1.0", "end")
        self._focus_sel = sel
        self._mark_focus_lines()
        if sel is None:
            return
        self.text.tag_add("focus", self._idx(sel.start), self._idx(sel.end))
        self.text.see(self._idx(sel.end))
        self.text.see(self._idx(sel.start))

    def see_line(self, line: int) -> None:
        idx = f"{max(line, 1)}.0"
        self.text.see(idx)
        self.text.mark_set("insert", idx)

    def screen_point(self, sel: TextSelection) -> tuple[int, int]:
        """選取範圍結尾附近的螢幕座標，用來擺浮窗。"""
        self.text.update_idletasks()
        bbox = self.text.bbox(self._idx(sel.end)) or self.text.bbox(self._idx(sel.start))
        if bbox:
            x, y, _, h = bbox
            return self.text.winfo_rootx() + x + 12, self.text.winfo_rooty() + y + h + 8
        return self.text.winfo_rootx() + 40, self.text.winfo_rooty() + 40


# ====================================================================== 左側：Excel 格線

class GridViewer(ttk.Frame):
    COL_W, ROW_H, HDR_W, HDR_H = 110, 24, 52, 24

    def __init__(self, master, doc: WorkbookDocument, on_annotation_click):
        super().__init__(master, style="Group.TFrame")
        self.doc = doc
        self.on_annotation_click = on_annotation_click
        top = tk.Frame(self, background=T["group"])
        top.grid(row=0, column=0, columnspan=2, sticky="ew")
        label(top, "工作表", "sub").pack(side="left", padx=(10, 4))
        self.sheet_var = tk.StringVar(value=doc.sheets[0].name)
        self.sheet_box = ttk.Combobox(top, textvariable=self.sheet_var, state="readonly",
                                      values=[s.name for s in doc.sheets], width=24)
        self.sheet_box.pack(side="left", padx=4, pady=6)
        self.sheet_box.bind("<<ComboboxSelected>>", lambda e: self.switch_sheet(self.sheet_var.get()))
        self.canvas = tk.Canvas(self, background=T["group"], highlightthickness=0,
                                xscrollincrement=self.COL_W, yscrollincrement=self.ROW_H)
        self.ys = ttk.Scrollbar(self, orient="vertical", command=self._yview)
        self.xs = ttk.Scrollbar(self, orient="horizontal", command=self._xview)
        self.canvas.configure(yscrollcommand=self.ys.set, xscrollcommand=self.xs.set)
        self.canvas.grid(row=1, column=0, sticky="nsew")
        self.ys.grid(row=1, column=1, sticky="ns")
        self.xs.grid(row=2, column=0, sticky="ew")
        self.info = tk.Text(self, height=3, wrap="word", font=F["small"], relief="flat", bd=0, padx=10, pady=6,
                            background=T["bar"], foreground=T["sub"], highlightthickness=0)
        self.info.grid(row=3, column=0, columnspan=2, sticky="ew")
        self.info.configure(state="disabled")
        self.rowconfigure(1, weight=1)
        self.columnconfigure(0, weight=1)
        self.sel: CellSelection | None = None
        self._drag_origin: tuple[int, int] | None = None
        self.pending: CellSelection | None = None
        self.focus_sel: CellSelection | None = None
        self.annotated: dict[str, list[tuple[str, CellSelection]]] = {}
        self.canvas.bind("<Configure>", lambda e: self.redraw())
        self.canvas.bind("<ButtonPress-1>", self._on_press)
        self.canvas.bind("<B1-Motion>", self._on_drag)
        self.canvas.bind("<Shift-ButtonPress-1>", self._on_shift_press)
        self.canvas.bind("<Double-Button-1>", self._on_double)
        self.canvas.bind("<MouseWheel>", self._on_wheel)
        self.canvas.bind("<Shift-MouseWheel>", lambda e: self._on_wheel(e, horizontal=True))
        self.canvas.bind("<Button-4>", lambda e: self._yview("scroll", -3, "units"))
        self.canvas.bind("<Button-5>", lambda e: self._yview("scroll", 3, "units"))
        self.switch_sheet(doc.sheets[0].name)

    # ---------------------------------------------------------------- 工作表
    @property
    def sheet(self):
        return self.doc.sheet(self.sheet_var.get())

    def switch_sheet(self, name: str) -> None:
        self.sheet_var.set(name)
        sh = self.sheet
        self.n_rows = min(max(sh.max_row + 30, 60), 1_048_576)
        self.n_cols = min(max(sh.max_col + 5, 15), 16_384)
        w = self.HDR_W + self.n_cols * self.COL_W
        h = self.HDR_H + self.n_rows * self.ROW_H
        self.canvas.configure(scrollregion=(0, 0, w, h))
        if self.sel and self.sel.sheet != name:
            self.sel = None
        self.canvas.xview_moveto(0)
        self.canvas.yview_moveto(0)
        self.redraw()
        self._update_info()

    # ---------------------------------------------------------------- 捲動
    def _yview(self, *args):
        self.canvas.yview(*args)
        self.redraw()

    def _xview(self, *args):
        self.canvas.xview(*args)
        self.redraw()

    def _on_wheel(self, event, horizontal=False):
        step = -1 if event.delta > 0 else 1
        (self._xview if horizontal else self._yview)("scroll", step * 3, "units")

    # ---------------------------------------------------------------- 座標
    def _rect(self, r1, c1, r2, c2):
        """儲存格範圍在 canvas 上的座標（扣掉固定表頭）。"""
        return (self.HDR_W + (c1 - 1) * self.COL_W, self.HDR_H + (r1 - 1) * self.ROW_H,
                self.HDR_W + c2 * self.COL_W, self.HDR_H + r2 * self.ROW_H)

    # ---------------------------------------------------------------- 滑鼠選取
    def _on_press(self, event):
        self.canvas.focus_set()
        cell = self._cell_at(event)
        if not cell:
            return
        self._drag_origin = cell
        self.sel = CellSelection(self.sheet.name, cell[0], cell[1], cell[0], cell[1])
        self.redraw()
        self._update_info()

    def _on_shift_press(self, event):
        cell = self._cell_at(event)
        if not cell:
            return
        if self._drag_origin is None or self.sel is None:
            return self._on_press(event)
        o = self._drag_origin
        self.sel = CellSelection(self.sheet.name, o[0], o[1], cell[0], cell[1]).normalized()
        self.redraw()
        self._update_info()

    def _on_drag(self, event):
        if self._drag_origin is None:
            return
        # 拖到邊緣時自動捲動
        if event.y > self.canvas.winfo_height() - 5:
            self._yview("scroll", 1, "units")
        elif event.y < self.HDR_H:
            self._yview("scroll", -1, "units")
        if event.x > self.canvas.winfo_width() - 5:
            self._xview("scroll", 1, "units")
        elif event.x < self.HDR_W:
            self._xview("scroll", -1, "units")
        ev = type("E", (), {"x": min(max(event.x, self.HDR_W + 1), self.canvas.winfo_width() - 1),
                            "y": min(max(event.y, self.HDR_H + 1), self.canvas.winfo_height() - 1)})
        cell = self._cell_at(ev)
        if not cell:
            return
        o = self._drag_origin
        self.sel = CellSelection(self.sheet.name, o[0], o[1], cell[0], cell[1]).normalized()
        self.redraw()
        self._update_info()

    def _on_double(self, event):
        cell = self._cell_at(event)
        if not cell:
            return
        for ann_id, s in self.annotated.get(self.sheet.name, []):
            if s.r1 <= cell[0] <= s.r2 and s.c1 <= cell[1] <= s.c2:
                self.on_annotation_click(ann_id)
                return

    # ---------------------------------------------------------------- 對外介面
    def get_selection(self) -> CellSelection | None:
        return self.sel

    def set_selection(self, sel: CellSelection) -> None:
        if sel.sheet != self.sheet.name:
            self.switch_sheet(sel.sheet)
        self.sel = sel.normalized()
        self._drag_origin = (self.sel.r1, self.sel.c1)
        self.redraw()
        self._update_info()

    def mark_pending(self, sel: CellSelection | None) -> None:
        self.pending = sel
        self.redraw()

    def show_annotations(self, items: list[tuple[str, CellSelection]]) -> None:
        self.annotated = {}
        for ann_id, s in items:
            self.annotated.setdefault(s.sheet, []).append((ann_id, s))
        self.redraw()

    def highlight(self, sel: CellSelection | None) -> None:
        self.focus_sel = sel
        if sel is None:
            self.redraw()
            return
        if sel.sheet != self.sheet.name:
            self.switch_sheet(sel.sheet)  # 必要時切到對應工作表
        self.sel = sel
        self._drag_origin = (sel.r1, sel.c1)
        x1, y1, _, _ = self._rect(sel.r1, sel.c1, sel.r2, sel.c2)
        w = self.HDR_W + self.n_cols * self.COL_W
        h = self.HDR_H + self.n_rows * self.ROW_H
        self.canvas.xview_moveto(max(0, (x1 - self.HDR_W - self.COL_W) / w))
        self.canvas.yview_moveto(max(0, (y1 - self.HDR_H - 3 * self.ROW_H) / h))
        self.redraw()
        self._update_info()

    def screen_point(self, sel: CellSelection) -> tuple[int, int]:
        self.canvas.update_idletasks()
        _, _, x2, y2 = self._rect(sel.r1, sel.c1, sel.r2, sel.c2)
        x0, y0 = self.canvas.canvasx(0), self.canvas.canvasy(0)
        x = min(max(x2 - x0, 0), self.canvas.winfo_width())
        y = min(max(y2 - y0, 0), self.canvas.winfo_height())
        return self.canvas.winfo_rootx() + int(x) + 8, self.canvas.winfo_rooty() + int(y) + 8

    # ---------------------------------------------------------------- 繪製（只畫可見範圍）
    def redraw(self):
        cv = self.canvas
        cv.delete("all")
        sh = self.sheet
        x0, y0 = cv.canvasx(0), cv.canvasy(0)
        width, height = cv.winfo_width(), cv.winfo_height()
        c_first = max(1, int(x0 // self.COL_W) + 1)
        r_first = max(1, int(y0 // self.ROW_H) + 1)
        c_last = min(self.n_cols, c_first + width // self.COL_W + 1)
        r_last = min(self.n_rows, r_first + height // self.ROW_H + 1)
        # 以「可見區第一格對齊左上（表頭之後）」繪製；_cell_at 用相同基準換算
        def X(c):
            return x0 + self.HDR_W + (c - c_first) * self.COL_W

        def Y(r):
            return y0 + self.HDR_H + (r - r_first) * self.ROW_H

        self._X, self._Y, self._first = X, Y, (r_first, c_first)

        def in_view_rect(s):
            if s.sheet != sh.name:
                return None
            if s.r2 < r_first or s.r1 > r_last or s.c2 < c_first or s.c1 > c_last:
                return None
            return (X(max(s.c1, c_first)), Y(max(s.r1, r_first)),
                    X(min(s.c2, c_last) + 1), Y(min(s.r2, r_last) + 1))

        annotated_cells = set()
        for _, s in self.annotated.get(sh.name, []):
            rect = in_view_rect(s)
            if rect:
                cv.create_rectangle(*rect, fill=T["ann"], outline="")
            for r in range(max(s.r1, r_first), min(s.r2, r_last) + 1):
                for c in range(max(s.c1, c_first), min(s.c2, c_last) + 1):
                    annotated_cells.add((r, c))
        for s, color in ((self.pending, T["pending"]), (self.focus_sel, T["focus"])):
            if s:
                rect = in_view_rect(s)
                if rect:
                    cv.create_rectangle(*rect, fill=color, outline="")
        if self.sel:
            rect = in_view_rect(self.sel)
            if rect:
                cv.create_rectangle(*rect, fill=T["chip"], outline="")
        # 格線與內容
        for r in range(r_first, r_last + 1):
            cv.create_line(x0, Y(r + 1), x0 + width, Y(r + 1), fill=T["grid"])
        for c in range(c_first, c_last + 1):
            cv.create_line(X(c + 1), y0, X(c + 1), y0 + height, fill=T["grid"])
        for r in range(r_first, r_last + 1):
            for c in range(c_first, c_last + 1):
                cell = sh.cells.get((r, c))
                if cell:
                    txt = cell.value if cell.value != "" else (f"={cell.formula}" if cell.formula else "")
                    if len(txt) > 14:
                        txt = txt[:13] + "…"
                    anchor_side = "e" if cell.kind in ("n", "") and cell.value and _is_number(cell.value) else "w"
                    xx = X(c + 1) - 4 if anchor_side == "e" else X(c) + 4
                    cv.create_text(xx, Y(r) + self.ROW_H / 2, text=txt, anchor=anchor_side, font=F["ui"],
                                   fill=T["formula"] if cell.formula else T["text"])
                if (r, c) in annotated_cells:
                    cv.create_polygon(X(c + 1) - 8, Y(r), X(c + 1), Y(r), X(c + 1), Y(r) + 8, fill=T["orange"])
        if self.sel:
            rect = in_view_rect(self.sel)
            if rect:
                cv.create_rectangle(*rect, outline=T["blue"], width=2)
        # 固定表頭
        cv.create_rectangle(x0, y0, x0 + width, y0 + self.HDR_H, fill=T["grid_hdr"], outline="")
        cv.create_rectangle(x0, y0, x0 + self.HDR_W, y0 + height, fill=T["grid_hdr"], outline="")
        for c in range(c_first, c_last + 1):
            cv.create_text(X(c) + self.COL_W / 2, y0 + self.HDR_H / 2, text=num_to_col(c), font=F["small"],
                           fill=T["sub"])
            cv.create_line(X(c + 1), y0, X(c + 1), y0 + self.HDR_H, fill=T["sep"])
        for r in range(r_first, r_last + 1):
            cv.create_text(x0 + self.HDR_W / 2, Y(r) + self.ROW_H / 2, text=str(r), font=F["small"], fill=T["sub"])
            cv.create_line(x0, Y(r + 1), x0 + self.HDR_W, Y(r + 1), fill=T["sep"])

    def _cell_at(self, event) -> tuple[int, int] | None:
        """滑鼠位置 → (列, 欄)，以目前可見區第一格為基準。"""
        if event.x < self.HDR_W or event.y < self.HDR_H:
            return None
        r_first, c_first = getattr(self, "_first", (1, 1))
        c = c_first + int((event.x - self.HDR_W) // self.COL_W)
        r = r_first + int((event.y - self.HDR_H) // self.ROW_H)
        if 1 <= r <= self.n_rows and 1 <= c <= self.n_cols:
            return r, c
        return None

    def _update_info(self):
        lines = []
        if self.sel:
            s = self.sel
            ref = cell_name(s.r1, s.c1) if (s.r1, s.c1) == (s.r2, s.c2) else \
                f"{cell_name(s.r1, s.c1)}:{cell_name(s.r2, s.c2)}"
            lines.append(f"{s.sheet}!{ref}")
            cell = self.sheet.cells.get((s.r1, s.c1)) if s.sheet == self.sheet.name else None
            if cell:
                lines.append(f"值：{cell.value}")
                if cell.formula:
                    lines.append(f"公式：={cell.formula}（不計算，顯示檔案內的快取值）")
        self.info.configure(state="normal")
        self.info.delete("1.0", "end")
        self.info.insert("1.0", "\n".join(lines) or "點選或拖曳選取儲存格")
        self.info.configure(state="disabled")


def _is_number(s: str) -> bool:
    try:
        float(s)
        return True
    except ValueError:
        return False


# ====================================================================== 浮動小視窗


class TagEditor(tk.Frame):
    """標籤輸入：已選標籤以小膠囊顯示（✕ 移除），輸入框有自動完成；Enter 或逗號加入，空白時 Backspace 移除最後一個。"""

    def __init__(self, master, initial: list[str], known: list[str], on_change=None, color_of=None):
        super().__init__(master, background=T["bg"])
        self.known = list(known)
        self.tags: list[str] = []
        self.on_change = on_change
        self.color_of = color_of or (lambda t: None)
        box = tk.Frame(self, background=T["group"], highlightthickness=1, highlightbackground=T["sep"],
                       highlightcolor=T["blue"])
        box.pack(fill="x")
        self.chips = tk.Frame(box, background=T["group"])
        self.chips.pack(side="left", padx=(4, 0))
        self.entry = tk.Entry(box, relief="flat", font=F["body"], width=12, background=T["group"],
                              foreground=T["text"], insertbackground=T["text"], highlightthickness=0, bd=0)
        self.entry.pack(side="left", fill="x", expand=True, padx=6, pady=6)
        self.suggest = tk.Listbox(self, height=4, font=F["ui"], activestyle="none", exportselection=False,
                                  background=T["group"], foreground=T["text"], selectbackground=T["blue"],
                                  selectforeground="#ffffff", highlightthickness=1,
                                  highlightbackground=T["sep"], relief="flat")
        common = tk.Frame(self, background=T["bg"])
        common.pack(fill="x", pady=(6, 0))
        label(common, "常用", "sub").pack(side="left", padx=(0, 6))
        for t in self.known[:6]:
            chip(common, t, self.color_of(t), command=lambda t=t: self.add(t)).pack(side="left", padx=2)
        self._common = common
        for t in initial:
            self.add(t, notify=False)
        self.entry.bind("<Return>", self._on_enter)
        self.entry.bind("<KP_Enter>", self._on_enter)
        self.entry.bind("<comma>", self._on_enter)
        self.entry.bind("<BackSpace>", self._on_backspace)
        self.entry.bind("<KeyRelease>", self._on_key)
        self.entry.bind("<Down>", self._focus_suggest)
        self.entry.bind("<Escape>", self._on_escape)
        self.suggest.bind("<Return>", self._pick)
        self.suggest.bind("<Double-Button-1>", self._pick)
        self.suggest.bind("<Escape>", self._on_escape)

    # ---------------------------------------------------------------- 標籤
    def add(self, tag: str, notify: bool = True) -> None:
        from .store import normalize_tags
        new = normalize_tags(self.tags + [tag], self.known)
        if new == self.tags:
            return
        self.tags = new
        self._render()
        if notify and self.on_change:
            self.on_change()

    def remove(self, tag: str) -> None:
        self.tags = [t for t in self.tags if t != tag]
        self._render()
        if self.on_change:
            self.on_change()

    def _render(self):
        for w in self.chips.winfo_children():
            w.destroy()
        for t in self.tags:
            c = chip(self.chips, f"{t}  ✕", self.color_of(t), command=lambda t=t: self.remove(t))
            c.pack(side="left", padx=2, pady=4)

    def pending_text(self) -> str:
        return self.entry.get().strip()

    def commit_pending(self) -> None:
        """儲存前把輸入框裡還沒按 Enter 的文字也加進去。"""
        if self.pending_text():
            self.add(self.pending_text())
            self.entry.delete(0, "end")

    # ---------------------------------------------------------------- 自動完成
    def _matches(self) -> list[str]:
        q = self.pending_text().casefold()
        have = {t.casefold() for t in self.tags}
        return [t for t in self.known if q in t.casefold() and t.casefold() not in have][:8] if q else []

    def _on_key(self, event):
        if event.keysym in ("Return", "KP_Enter", "Escape", "Down", "Up", "comma"):
            return
        items = self._matches()
        self.suggest.delete(0, "end")
        for t in items:
            self.suggest.insert("end", t)
        if self.pending_text() and not any(t.casefold() == self.pending_text().casefold() for t in items):
            self.suggest.insert("end", f"＋ 新增標籤「{self.pending_text()}」")
        if self.suggest.size():
            self.suggest.pack(fill="x", before=self._common, pady=(2, 0))
            self.suggest.selection_clear(0, "end")
            self.suggest.selection_set(0)
        else:
            self.suggest.pack_forget()

    def _hide_suggest(self):
        self.suggest.pack_forget()

    def _on_enter(self, event):
        if self.suggest.winfo_ismapped() and self.suggest.curselection() and event.keysym != "comma":
            return self._pick(event)
        if self.pending_text():
            self.add(self.pending_text())
        self.entry.delete(0, "end")
        self._hide_suggest()
        return "break"

    def _pick(self, event=None):
        sel = self.suggest.curselection()
        if sel:
            value = self.suggest.get(sel[0])
            if value.startswith("＋ 新增標籤"):
                value = self.pending_text()
            self.add(value)
        self.entry.delete(0, "end")
        self._hide_suggest()
        self.entry.focus_set()
        return "break"

    def _focus_suggest(self, event):
        if self.suggest.winfo_ismapped():
            self.suggest.focus_set()
            return "break"

    def _on_backspace(self, event):
        if not self.entry.get() and self.tags:
            self.remove(self.tags[-1])
            return "break"

    def _on_escape(self, event):
        if self.suggest.winfo_ismapped():  # 先關掉建議清單，不關浮窗
            self._hide_suggest()
            self.entry.focus_set()
            return "break"
        return None


class NotePopup(tk.Toplevel):
    """寫旁註的小視窗。可拖動；超出螢幕會移回可見範圍；Esc 關閉（有未存內容先確認）。"""

    def __init__(self, master, title: str, excerpt: str, initial: str, near: tuple[int, int],
                 on_save, on_close, initial_tags: list[str] | None = None, known_tags: list[str] | None = None,
                 color_of=None):
        super().__init__(master, background=T["bg"])
        self.title(title)
        self.transient(master.winfo_toplevel())  # 跟主視窗一起，不全域置頂
        self.on_save, self.on_close = on_save, on_close
        self.initial = initial
        self.initial_tags = list(initial_tags or [])
        self.minsize(360, 380)
        frm = tk.Frame(self, background=T["bg"], padx=16, pady=12)
        frm.pack(fill="both", expand=True)
        head = tk.Frame(frm, background=T["bg"])
        head.pack(fill="x", pady=(0, 8))
        Link(head, "取消", self.cancel).pack(side="left")
        label(head, title, "title").pack(side="left", expand=True)
        Link(head, "儲存", self.save, font=F["body_b"]).pack(side="right")
        label(frm, "原文／儲存格摘錄", "sub").pack(anchor="w")
        self.excerpt = tk.Text(frm, height=3, wrap="word", font=F["code_small"] if False else F["small"],
                               background=T["fill"], foreground=T["sub"], relief="flat", bd=0, padx=8, pady=6,
                               highlightthickness=0)
        self.excerpt.insert("1.0", excerpt)
        self.excerpt.configure(state="disabled")
        self.excerpt.pack(fill="x", pady=(4, 10))
        label(frm, "留言", "sub").pack(anchor="w")
        self.comment = themed_text(frm, height=6, wrap="word", undo=True)
        self.comment.insert("1.0", initial)
        self.comment.pack(fill="both", expand=True, pady=(4, 10))
        label(frm, "標籤（Enter 加入）", "sub").pack(anchor="w")
        self.tag_editor = TagEditor(frm, self.initial_tags, known_tags or [], color_of=color_of)
        self.tag_editor.pack(fill="x", pady=(4, 10))
        btns = tk.Frame(frm, background=T["bg"])
        btns.pack(fill="x")
        label(btns, "Ctrl+Enter 儲存，Esc 取消", "sub").pack(side="left")
        Pill(btns, "儲存", self.save).pack(side="right")
        Pill(btns, "取消", self.cancel, kind="plain").pack(side="right", padx=8)
        self.protocol("WM_DELETE_WINDOW", self.cancel)
        self.bind("<Escape>", lambda e: (self.cancel(), "break")[1])
        self.comment.bind("<Control-Return>", lambda e: (self.save(), "break")[1])
        self._clamp_job = None
        self.bind("<Configure>", self._on_configure)
        self.geometry(f"460x500+{near[0]}+{near[1]}")
        self.update_idletasks()
        self.clamp_to_screen()
        self.after_idle(self._focus_comment)

    def _focus_comment(self):
        try:
            self.lift()
            self.focus_force()
            self.comment.focus_set()
            self.comment.mark_set("insert", "end-1c")
        except tk.TclError:
            pass

    @property
    def text_value(self) -> str:
        return self.comment.get("1.0", "end-1c")

    @property
    def tags_value(self) -> list[str]:
        return list(self.tag_editor.tags)

    @property
    def dirty(self) -> bool:
        return (self.text_value != self.initial or self.tags_value != self.initial_tags
                or bool(self.tag_editor.pending_text()))

    def _on_configure(self, event):
        if event.widget is not self or getattr(self, "_closing", False):
            return
        if self._clamp_job:
            self.after_cancel(self._clamp_job)
        self._clamp_job = self.after(250, self.clamp_to_screen)

    def clamp_to_screen(self):
        """視窗若被拖出螢幕，移回可見範圍。"""
        self._clamp_job = None
        try:
            w, h = self.winfo_width(), self.winfo_height()
            if w <= 1:
                w, h = self.winfo_reqwidth(), self.winfo_reqheight()
            x, y = self.winfo_x(), self.winfo_y()
            vx, vy = self.winfo_vrootx(), self.winfo_vrooty()
            sw = self.winfo_vrootwidth() or self.winfo_screenwidth()
            sh = self.winfo_vrootheight() or self.winfo_screenheight()
            left, top = -vx, -vy
            nx = min(max(x, left), left + max(sw - w, 0))
            ny = min(max(y, top), top + max(sh - h - 40, 0))  # 預留工作列
            if (nx, ny) != (x, y):
                self.geometry(f"+{nx}+{ny}")
        except tk.TclError:
            pass

    def save(self) -> bool:
        if not self.text_value.strip():
            messagebox.showwarning("留言空白", "請輸入留言內容。", parent=self)
            self.comment.focus_set()
            return False
        self.tag_editor.commit_pending()
        if self.on_save(self.text_value, self.tags_value):
            self._close()
            return True
        self.comment.focus_set()
        return False

    def cancel(self, ask: bool = True) -> bool:
        if ask and self.dirty:
            if not messagebox.askyesno("放棄留言？", "留言尚未儲存，確定要放棄嗎？", parent=self):
                self.comment.focus_set()
                return False
        self._close()
        return True

    def destroy(self):
        self._closing = True
        if self._clamp_job:
            try:
                self.after_cancel(self._clamp_job)
            except tk.TclError:
                pass
            self._clamp_job = None
        super().destroy()

    def _close(self):
        try:
            self.destroy()
        finally:
            self.on_close()


# ====================================================================== 共用小工具

class ScrollFrame(tk.Frame):
    def __init__(self, master, bg=None):
        bg = bg or T["bg"]
        super().__init__(master, background=bg)
        self.canvas = tk.Canvas(self, highlightthickness=0, background=bg, bd=0)
        self.sb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas, background=bg)
        self.inner.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self._win, width=e.width))
        self.canvas.configure(yscrollcommand=self.sb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.sb.pack(side="right", fill="y")
        for w in (self.canvas, self.inner):
            w.bind("<Enter>", lambda e: self._bind_wheel(True))
            w.bind("<Leave>", lambda e: self._bind_wheel(False))

    def _bind_wheel(self, on):
        if on:
            self.canvas.bind_all("<MouseWheel>", lambda e: self.canvas.yview_scroll(-1 if e.delta > 0 else 1, "units"))
        else:
            self.canvas.unbind_all("<MouseWheel>")


class RoundedPanel(tk.Canvas):
    """可伸縮的圓角白底面板（放文件檢視器）。內容放在 .inner。"""

    def __init__(self, master, radius=14, margin=6):
        super().__init__(master, highlightthickness=0, bd=0, background=T["bg"])
        self.radius, self.margin = radius, margin
        self.inner = tk.Frame(self, background=T["group"])
        self._win = self.create_window(margin, margin, window=self.inner, anchor="nw")
        self.bind("<Configure>", self._fit)

    def _fit(self, event):
        w, h, m = event.width, event.height, self.margin
        self.delete("bg")
        round_rect(self, 0, 0, w, h, self.radius, fill=T["group"], outline="", tags="bg")
        self.tag_lower("bg")
        self.itemconfigure(self._win, width=max(w - 2 * m, 10), height=max(h - 2 * m, 10))


def reveal_in_explorer(path: str) -> bool:
    """開啟檔案所在資料夾（Windows 會選取該檔案）；檔案不在時開啟資料夾。回傳是否成功開啟。"""
    import subprocess
    folder = os.path.dirname(path)
    # 要寫完整路徑：只寫 explorer 的話，Windows 會先執行目前資料夾裡的同名程式
    explorer = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "explorer.exe")
    try:
        if IS_WINDOWS:
            if os.path.exists(path):
                subprocess.Popen([explorer, "/select,", os.path.normpath(path)])
            elif os.path.isdir(folder):
                subprocess.Popen([explorer, os.path.normpath(folder)])
            else:
                return False
            return True
        if sys.platform == "darwin":
            subprocess.Popen(["open", "-R", path] if os.path.exists(path) else ["open", folder])
            return True
        if os.path.isdir(folder):
            subprocess.Popen(["xdg-open", folder])
            return True
    except OSError:
        pass
    return False


open_folder = reveal_in_explorer


def open_with_default(path: str) -> bool:
    """用系統預設程式開啟文件（Word、Excel、Notepad++…）。只開檔，不修改。"""
    import subprocess
    if not os.path.isfile(path):
        return False
    try:
        if IS_WINDOWS:
            os.startfile(os.path.normpath(path))  # noqa: 只在 Windows 存在
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
        return True
    except OSError:
        return False


def friendly_time(iso: str) -> str:
    from datetime import datetime, timedelta
    try:
        t = datetime.fromisoformat(iso)
    except ValueError:
        return iso[:16].replace("T", " ")
    now = datetime.now(t.tzinfo)
    if t.date() == now.date():
        return f"今天 {t:%H:%M}"
    if t.date() == (now - timedelta(days=1)).date():
        return f"昨天 {t:%H:%M}"
    if t.year == now.year:
        return f"{t.month}/{t.day} {t:%H:%M}"
    return f"{t:%Y/%m/%d}"


def location_text(view, exists: bool = True) -> str:
    if not exists:
        return "檔案不存在"
    if view.location:
        return view.location_label
    return "待重新定位" + (f"（原{view.original_location}）" if view.original_location else "")


def page_header(master, title: str, subtitle: str = "") -> tk.Frame:
    h = tk.Frame(master, background=T["bg"])
    h.pack(fill="x", padx=18, pady=(14, 8))
    label(h, title, "large").pack(side="left")
    var = tk.StringVar(value=subtitle)
    tk.Label(h, textvariable=var, font=F["small"], foreground=T["sub"], background=T["bg"]).pack(
        side="left", padx=10, pady=(8, 0))
    h.subtitle = var
    return h


# ====================================================================== 全部註記（跨文件：搜尋、類別、標籤）

class AllNotesWindow(tk.Toplevel):
    COLS = (("file", "檔名", 150), ("location", "目前位置", 170), ("category", "類別", 60),
            ("comment", "留言", 230), ("tags", "標籤", 130), ("score", "相符度", 64), ("status", "處理狀態", 70),
            ("created", "建立時間", 120), ("path", "完整路徑", 300))

    def __init__(self, app: "App"):
        super().__init__(app.root, background=T["bg"])
        self.app = app
        self.title("全部註記")
        self.geometry("1240x680")
        self.minsize(900, 480)
        self.selected_tags: list[str] = []
        self.selected_cats: list[str] = []
        self.mode = tk.StringVar(value="all")
        self.show_resolved = tk.BooleanVar(value=True)
        self.rows: dict[str, tuple] = {}
        self._all: list = []
        self.header = page_header(self, "全部註記")
        Pill(self.header, "匯出…", self.export, kind="plain").pack(side="right")
        Link(self.header, "重新整理", self.refresh).pack(side="right", padx=14)
        self.search = SearchField(self, "搜尋留言、原文、標籤、檔名（空白分隔多個關鍵字，可容許錯字）",
                                  on_change=lambda q: self.apply_filter())
        self.search.pack(fill="x", padx=18, pady=(0, 10))
        row = tk.Frame(self, background=T["bg"])
        row.pack(fill="x", padx=18, pady=2)
        label(row, "類別", "sub", width=4, anchor="w").pack(side="left")
        self.cat_bar = tk.Frame(row, background=T["bg"])
        self.cat_bar.pack(side="left", fill="x", expand=True)
        row = tk.Frame(self, background=T["bg"])
        row.pack(fill="x", padx=18, pady=(6, 2))
        label(row, "標籤", "sub", width=4, anchor="w").pack(side="left")
        self.tag_bar = tk.Frame(row, background=T["bg"])
        self.tag_bar.pack(side="left", fill="x", expand=True)
        opts = tk.Frame(self, background=T["bg"])
        opts.pack(fill="x", padx=18, pady=(8, 8))
        self.mode_seg = Segmented(opts, [("all", "同時符合"), ("any", "符合任一")], self.mode,
                                  command=self.apply_filter, width=200)
        self.mode_seg.pack(side="left")
        label(opts, "顯示已解決", "ui").pack(side="left", padx=(20, 6))
        Switch(opts, self.show_resolved, command=self.apply_filter).pack(side="left")
        body = tk.Frame(self, background=T["group"], highlightthickness=1, highlightbackground=T["sep"])
        body.pack(fill="both", expand=True, padx=18)
        self.tree = ttk.Treeview(body, columns=[c[0] for c in self.COLS], show="headings", selectmode="browse")
        for key, title, width in self.COLS:
            self.tree.heading(key, text=title, anchor="w")
            self.tree.column(key, width=width, anchor="w", stretch=key in ("comment", "path"))
        sb = ttk.Scrollbar(body, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.tag_configure("resolved", foreground=T["resolved_fg"])
        self.tree.tag_configure("missing", foreground=T["red"])
        self.tree.bind("<Double-Button-1>", lambda e: self.open_selected())
        self.tree.bind("<Return>", lambda e: self.open_selected())
        bottom = tk.Frame(self, background=T["bg"])
        bottom.pack(fill="x", padx=18, pady=12)
        self.count_var = tk.StringVar()
        tk.Label(bottom, textvariable=self.count_var, font=F["small"], foreground=T["sub"],
                 background=T["bg"]).pack(side="left")
        Pill(bottom, "開啟並定位", self.open_selected).pack(side="right")
        Pill(bottom, "開啟文件", self.open_file_selected, kind="plain").pack(side="right", padx=(0, 8))
        Pill(bottom, "開啟資料夾", self.reveal_selected, kind="plain").pack(side="right", padx=(0, 8))
        Pill(bottom, "複製位置", self.copy_selected, kind="plain").pack(side="right", padx=(0, 8))
        self.protocol("WM_DELETE_WINDOW", self._close)
        self.bind("<Control-f>", lambda e: (self.search.focus(), "break")[1])
        self.bind("<Control-F>", lambda e: (self.search.focus(), "break")[1])
        self.bind("<Escape>", lambda e: self._close())
        self.refresh()

    def _close(self):
        self.app.all_notes = None
        self.destroy()

    def set_filter(self, tags: list[str]):
        self.selected_tags = list(tags)
        self.refresh()
        self.lift()

    def _toggle(self, tag: str | None):
        if tag is None:
            self.selected_tags = []
        elif tag in self.selected_tags:
            self.selected_tags.remove(tag)
        else:
            self.selected_tags.append(tag)
        self.apply_filter()

    def _toggle_cat(self, cat: str | None):
        if cat is None:
            self.selected_cats = []
        elif cat in self.selected_cats:
            self.selected_cats.remove(cat)
        else:
            self.selected_cats.append(cat)
        self.apply_filter()

    def _render_bars(self, known: list[str], cat_counts: dict):
        for bar in (self.tag_bar, self.cat_bar):
            for w in bar.winfo_children():
                w.destroy()
        chip(self.cat_bar, "全部", None, lambda: self._toggle_cat(None), on=not self.selected_cats).pack(
            side="left", padx=(0, 6))
        for c in extras.CATEGORIES:
            n = cat_counts.get(c, 0)
            chip(self.cat_bar, f"{c} {n}", None, lambda c=c: self._toggle_cat(c),
                 on=c in self.selected_cats).pack(side="left", padx=(0, 6))
        sel = {t.casefold() for t in self.selected_tags}
        chip(self.tag_bar, "全部", None, lambda: self._toggle(None), on=not self.selected_tags).pack(
            side="left", padx=(0, 6))
        store = self.app.service.store
        for t in known[:30]:
            chip(self.tag_bar, t, store.tag_color(t), lambda t=t: self._toggle(t),
                 on=t.casefold() in sel).pack(side="left", padx=(0, 6))

    def refresh(self):
        """重讀所有文件、重算位置；之後的搜尋與篩選只在記憶體裡做，打字不會卡。"""
        self._all = self.app.service.all_views()
        self.apply_filter()

    def apply_filter(self):
        svc = self.app.service
        want = {t.casefold() for t in self.selected_tags}
        mode = self.mode.get()
        cat_counts: dict[str, int] = {}
        rows = []
        for view, exists in self._all:
            ann = view.annotation
            if not self.show_resolved.get() and ann.status == STATUS_RESOLVED:
                continue
            have = {t.casefold() for t in ann.tags}
            if want and (not (want & have) if mode == "any" else not want <= have):
                continue
            cat = extras.category_of(ann.doc_path or ann.doc_key)
            cat_counts[cat] = cat_counts.get(cat, 0) + 1
            rows.append((view, exists))
        query = self.search.get()
        scored = extras.filter_rows(rows, query, self.selected_cats or None,
                                    haystack=lambda r: extras.search_haystack(r[0].annotation, r[0]))
        self._render_bars(svc.known_tags(), cat_counts)
        self.mode_seg.refresh()
        self.tree.delete(*self.tree.get_children())
        self.rows = {}
        for score, (view, exists) in scored:
            ann = view.annotation
            path = ann.doc_path or ann.doc_key
            tags = ("missing",) if not exists else (("resolved",) if ann.status == STATUS_RESOLVED else ())
            iid = self.tree.insert("", "end", tags=tags, values=(
                os.path.basename(path),
                location_text(view, exists),
                extras.category_of(path),
                ann.comment.replace("\n", " ")[:80],
                ", ".join(ann.tags),
                f"{round(score * 100)}%" if query.strip() else "",
                "已解決" if ann.status == STATUS_RESOLVED else "未解決",
                ann.created_at[:16].replace("T", " "),
                path + ("　⚠ 檔案不存在" if not exists else ""),
            ))
            self.rows[iid] = (ann, path, exists, view)
        self.count_var.set(f"符合 {len(scored)} 則（共 {len(self._all)} 則）")
        self.header.subtitle.set(f"{len(self._all)} 則")

    def visible_views(self):
        return [self.rows[i][3] for i in self.tree.get_children()]

    def _current(self):
        sel = self.tree.selection()
        return self.rows.get(sel[0]) if sel else None

    def open_selected(self):
        cur = self._current()
        if not cur:
            return
        ann, path, exists, _ = cur
        if not exists:
            if messagebox.askyesno("檔案不存在", f"找不到這個檔案，註記仍保留：\n{path}\n\n"
                                   "檔案是不是搬家或改名了？要開啟「檔案搬家後重新連結」嗎？", parent=self):
                self.app.show_relink(path)
            return
        self.app.open_and_jump(path, ann.id)

    def copy_selected(self):
        cur = self._current()
        if cur:
            text = self.app.copy_location(cur[3])
            self.count_var.set(f"已複製：{text}")

    def reveal_selected(self):
        cur = self._current()
        if cur and not open_folder(cur[1]):
            messagebox.showinfo("開啟資料夾", f"檔案與所在資料夾都不存在：\n{cur[1]}", parent=self)

    def open_file_selected(self):
        cur = self._current()
        if cur and not open_with_default(cur[1]):
            messagebox.showinfo("開啟文件", f"無法開啟（檔案不存在或沒有預設程式）：\n{cur[1]}", parent=self)

    def export(self):
        from .windows import ExportDialog
        ExportDialog(self, self.visible_views())


# ====================================================================== 主程式

class App:
    def __init__(self, root: tk.Tk, service: AnnotationService):
        self.root = root
        self.service = service
        self.viewer: TextViewer | GridViewer | None = None
        self.popup: NotePopup | None = None
        self.selected_card: str | None = None
        self.all_notes: AllNotesWindow | None = None
        self.windows: dict[str, tk.Toplevel] = {}
        self.settings = load_settings(service.store.data_dir)
        self._apply_store_settings()
        set_theme(self.settings["theme"])
        init_fonts(root)
        self.card_filter = tk.StringVar(value="all")
        self.card_query = ""
        root.title(f"本機文件旁註 v{__version__}")
        root.geometry("1280x800")
        root.minsize(900, 560)
        self._after_ids: set[str] = set()
        self._build()
        self._bind_keys()
        root.protocol("WM_DELETE_WINDOW", self.quit)
        root.bind("<Destroy>", self._on_root_destroy, add="+")
        self._show_store_state()

    @property
    def show_resolved(self) -> bool:
        return self.card_filter.get() != "open"

    def _apply_store_settings(self):
        st = self.service.store
        st.backup_keep = self.settings["backup_keep"]
        st.backup_enabled = self.settings["backup_enabled"]

    def save_settings(self):
        save_settings(self.settings, self.service.store.data_dir)
        self._apply_store_settings()

    def _after(self, ms: int, fn):
        """root.after 的包裝：視窗關閉時統一取消，避免殘留的排程在關閉後報錯。"""
        def run():
            self._after_ids.discard(job)
            fn()
        job = self.root.after(ms, run)
        self._after_ids.add(job)
        return job

    def _on_root_destroy(self, event):
        if event.widget is not self.root:
            return
        for job in list(self._after_ids):
            try:
                self.root.after_cancel(job)
            except tk.TclError:
                pass
        self._after_ids.clear()

    # ---------------------------------------------------------------- 版面（iOS 風格）
    def _build(self):
        root = self.root
        style_ttk(root)
        root.configure(background=T["bg"])
        nav = tk.Frame(root, background=T["bar"], height=60)
        nav.pack(fill="x")
        nav.pack_propagate(False)
        left = tk.Frame(nav, background=T["bar"])
        left.pack(side="left", padx=(18, 0))
        Link(left, "開啟…", self.open_dialog).pack(side="left")
        right = tk.Frame(nav, background=T["bar"])
        right.pack(side="right", padx=(0, 18))
        Pill(right, "＋ 新增註解", self.add_note).pack(side="right")
        self.more_link = Link(right, "⋯", self.show_more_menu, font=(F["family"], 16, "bold"))
        self.more_link.pack(side="right", padx=(0, 16))
        Link(right, "☾" if T["name"] == "light" else "☀", self.toggle_theme,
             font=(F["family"], 14)).pack(side="right", padx=(0, 14))
        Link(right, "全部註記", self.show_all_notes).pack(side="right", padx=(0, 18))
        Link(right, "重新載入", self.reload).pack(side="right", padx=(0, 18))
        center = tk.Frame(nav, background=T["bar"])
        center.pack(side="left", expand=True)
        self.title_var = tk.StringVar(value="本機文件旁註")
        self.path_var = tk.StringVar(value="尚未開啟文件")
        tk.Label(center, textvariable=self.title_var, font=F["title"], foreground=T["text"],
                 background=T["bar"]).pack()
        tk.Label(center, textvariable=self.path_var, font=F["tiny"], foreground=T["sub"],
                 background=T["bar"]).pack()
        separator(root)
        self.store_banner = tk.Label(root, text="", background=T["banner"], foreground=T["banner_fg"],
                                     anchor="w", justify="left", font=F["small"], padx=12, pady=6)
        status = tk.Frame(root, background=T["bar"], height=28)
        status.pack(fill="x", side="bottom")
        status.pack_propagate(False)
        self.status_var = tk.StringVar(value=f"註記檔：{self.service.store.path}")
        tk.Label(status, textvariable=self.status_var, font=F["tiny"], foreground=T["sub"],
                 background=T["bar"], anchor="w").pack(side="left", fill="x", padx=14)
        tk.Frame(root, height=1, background=T["sep"]).pack(fill="x", side="bottom")
        self.paned = ttk.PanedWindow(root, orient="horizontal")
        self.paned.pack(fill="both", expand=True, padx=12, pady=12)
        left_holder = tk.Frame(self.paned, background=T["bg"])
        self.panel = RoundedPanel(left_holder)
        self.panel.pack(fill="both", expand=True, padx=(4, 6))
        self.left = self.panel.inner
        self.right = tk.Frame(self.paned, background=T["bg"], width=420)
        self.paned.add(left_holder, weight=3)
        self.paned.add(self.right, weight=1)
        self.placeholder = tk.Label(self.left, text="按左上角「開啟…」（Ctrl+O）\n選擇 .docx、.xlsx、.java、.txt 或 .sql",
                                    font=F["body"], foreground=T["sub"], background=T["group"], justify="center")
        self.placeholder.pack(fill="both", expand=True)
        head = tk.Frame(self.right, background=T["bg"])
        head.pack(fill="x", padx=(8, 4))
        label(head, "註記", "large").pack(side="left")
        self.count_var = tk.StringVar(value="")
        tk.Label(head, textvariable=self.count_var, font=F["small"], foreground=T["sub"],
                 background=T["bg"]).pack(side="left", padx=10, pady=(8, 0))
        self.segment = Segmented(self.right, [("all", "全部"), ("open", "未解決"), ("resolved", "已解決")],
                                 self.card_filter, command=self.refresh_cards)
        self.segment.pack(fill="x", padx=(8, 4), pady=(8, 8))
        self.card_search = SearchField(self.right, "搜尋這份文件的註記（Ctrl+F）", on_change=self._on_card_search)
        self.card_search.pack(fill="x", padx=(8, 4), pady=(0, 8))
        self.cards = ScrollFrame(self.right)
        self.cards.pack(fill="both", expand=True, padx=(8, 0))

    def _bind_keys(self):
        r = self.root

        def bind(seqs, fn):
            for s in seqs:
                r.bind_all(s, lambda e, fn=fn: (fn(), "break")[1])

        def ctrl_shift(letter):
            return [f"<Control-Shift-KeyPress-{letter.upper()}>", f"<Control-Shift-KeyPress-{letter.lower()}>"]

        bind(["<Control-Alt-KeyPress-m>", "<Control-Alt-KeyPress-M>"], self.add_note)
        bind(["<Control-KeyPress-f>"], self.focus_search)
        bind(["<KeyPress-F3>"], lambda: self.next_card(1))
        bind(["<Shift-KeyPress-F3>"], lambda: self.next_card(-1))
        bind(ctrl_shift("a"), self.show_all_notes)
        bind(["<Control-KeyPress-o>"], self.open_dialog)
        bind(["<KeyPress-F5>"], self.reload)
        bind(["<Control-Return>", "<Control-KP_Enter>"], self.toggle_selected_resolved)
        bind(ctrl_shift("d"), self.toggle_theme)
        bind(ctrl_shift("c"), self.copy_selected_location)

    def _show_store_state(self):
        if self.service.store.load_error:
            self.store_banner.configure(text="⚠ " + self.service.store.load_error +
                                        "\n可從右上角「⋯ → 備份與還原」還原較早的備份。")
            self.store_banner.pack(fill="x", before=self.paned)
        else:
            self.store_banner.pack_forget()

    def show_more_menu(self):
        m = tk.Menu(self.root, tearoff=False)
        n_orphan = None
        m.add_command(label="待重新定位總覽…", command=self.show_orphans)
        m.add_command(label="檔案搬家後重新連結…", command=self.show_relink)
        m.add_command(label="標籤管理…", command=self.show_tags)
        m.add_command(label="備份與還原…", command=self.show_backups)
        m.add_separator()
        m.add_command(label=("切換為淺色模式" if T["name"] == "dark" else "切換為深色模式") + "\tCtrl+Shift+D",
                      command=self.toggle_theme)
        m.add_command(label="鍵盤快捷鍵…", command=self.show_shortcuts)
        x = self.more_link.winfo_rootx()
        y = self.more_link.winfo_rooty() + self.more_link.winfo_height()
        try:
            m.tk_popup(x, y)
        finally:
            m.grab_release()
        return n_orphan

    # ---------------------------------------------------------------- 深色模式（換配色後重建畫面）
    def toggle_theme(self):
        self.apply_theme("dark" if T["name"] == "light" else "light")

    def apply_theme(self, name: str) -> bool:
        if not self.resolve_unsaved("切換外觀"):
            return False
        self.settings["theme"] = name
        self.save_settings()
        set_theme(name)
        reopen_all = self.all_notes is not None and self.all_notes.winfo_exists()
        if reopen_all:
            self.all_notes.destroy()
            self.all_notes = None
        for w in list(self.windows.values()):
            try:
                w.destroy()
            except tk.TclError:
                pass
        self.windows.clear()
        query = self.card_search.get() if hasattr(self, "card_search") else ""
        for w in self.root.winfo_children():
            if not isinstance(w, tk.Toplevel):
                w.destroy()
        self.viewer = None
        self._build()
        self._show_store_state()
        if query:
            self.card_search.set(query, fire=False)
            self.card_query = query
        if self.service.loaded is not None:
            self._show_doc()
            sel = self.service.view(self.selected_card) if self.selected_card else None
            if sel and sel.resolution.locatable:
                self.viewer.highlight(sel.resolution.selection)
        elif self.service.doc_path:
            self._show_error_doc(self.service.load_error or "")
        if reopen_all:
            self.show_all_notes()
        return True

    # ---------------------------------------------------------------- 文件
    def open_dialog(self):
        if not self.resolve_unsaved("開啟其他文件"):
            return
        path = filedialog.askopenfilename(parent=self.root, title="開啟文件", filetypes=FILE_TYPES)
        if path:
            self.open_path(path)

    def open_path(self, path: str, encoding: str | None = None) -> bool:
        try:
            self.service.open(path, encoding)
        except NeedEncodingError as exc:
            if messagebox.askyesno("需要選擇編碼",
                                   f"{exc}\n\n要改用 CP950（Big5，繁體中文 Windows 常見編碼）開啟嗎？\n"
                                   "選「否」則不開啟，避免以亂碼顯示。", parent=self.root):
                return self.open_path(path, "cp950")
            self._show_error_doc(str(exc))
            return False
        except DocumentError as exc:
            messagebox.showerror("無法開啟文件", str(exc), parent=self.root)
            self._show_error_doc(str(exc))
            return False
        self._show_doc()
        return True

    def reload(self):
        if not self.service.doc_path:
            messagebox.showinfo("重新載入", "尚未開啟文件。", parent=self.root)
            return
        if not self.resolve_unsaved("重新載入"):
            return
        self.open_path(self.service.doc_path)

    def _clear_left(self):
        for w in self.left.winfo_children():
            w.destroy()
        self.viewer = None

    def _set_title(self, extra: str = ""):
        p = self.service.doc_path or ""
        self.title_var.set(os.path.basename(p) or "本機文件旁註")
        self.path_var.set(" · ".join(x for x in (os.path.dirname(p), extras.category_of(p) if p else "", extra) if x))

    def _show_error_doc(self, msg: str):
        self._clear_left()
        self._set_title("無法顯示")
        tk.Label(self.left, text=f"文件無法顯示\n\n{msg}\n\n既有註記仍列在右側，未受影響。",
                 font=F["body"], foreground=T["red"], background=T["group"], justify="center",
                 wraplength=600).pack(fill="both", expand=True)
        self.refresh_cards()

    def _show_doc(self):
        self._clear_left()
        self.card_limit = CARD_PAGE
        loaded = self.service.loaded
        if isinstance(loaded.doc, FlowDocument):
            self.viewer = TextViewer(self.left, loaded.doc, self.focus_card)
        else:
            self.viewer = GridViewer(self.left, loaded.doc, self.focus_card)
        self.viewer.pack(fill="both", expand=True)
        enc = getattr(loaded.doc, "encoding", None)
        self._set_title(enc.upper() if enc else "")
        self.status_var.set(f"SHA-256：{loaded.sha256[:16]}…　註記檔：{self.service.store.path}")
        self.refresh_cards()

    # ---------------------------------------------------------------- 未存內容
    def resolve_unsaved(self, action: str) -> bool:
        """有開啟中的浮窗時先處理：儲存／放棄／取消動作。回傳 True 表示可以繼續。"""
        if not self.popup:
            return True
        if not self.popup.dirty:
            self.popup.cancel(ask=False)
            return True
        ans = messagebox.askyesnocancel("有未儲存的留言", f"{action}前，要先儲存目前的留言嗎？\n"
                                        "是：儲存　否：放棄　取消：返回繼續編輯", parent=self.popup)
        if ans is None:
            self.popup.lift()
            return False
        if ans:
            return self.popup.save()
        self.popup.cancel(ask=False)
        return True

    def quit(self):
        if self.resolve_unsaved("關閉程式"):
            if getattr(self, "host", None):
                self.host.close()
            self.root.destroy()

    # ---------------------------------------------------------------- 外部開檔請求（Notepad++、命令列）
    def bring_to_front(self):
        try:
            self.root.deiconify()
            self.root.lift()
            self.root.attributes("-topmost", True)  # 只短暫置頂，把視窗拉到前面
            self._after(300, lambda: self.root.attributes("-topmost", False))
            self.root.focus_force()
        except tk.TclError:
            pass

    def handle_request(self, path: str | None, line: int | None = None, select: str | None = None):
        """開啟 path；有 select 就在 line 附近找到那段文字、選好並跳出留言浮窗。"""
        self.bring_to_front()
        if not path:
            return None
        if not self.resolve_unsaved("開啟其他文件"):
            return None
        if not self.open_path(os.path.abspath(path)):
            return None
        viewer = self.viewer
        if not isinstance(viewer, TextViewer):
            return None  # Excel 等格線文件只開檔
        sel = find_text_near_line(viewer.doc, select, line) if select else None
        if sel is None:
            if line:
                viewer.see_line(line)
            if select and select.strip():
                messagebox.showinfo("找不到選取的文字",
                                    "在存檔後的內容中找不到你在編輯器選取的文字。\n"
                                    "可能是編輯器裡還有未存檔的修改，請先存檔再試，或直接在左側手動反白。",
                                    parent=self.root)
            return None
        viewer.set_selection(sel)
        viewer.text.see(viewer._idx(sel.start))
        self.root.update_idletasks()
        return self.add_note()

    def start_instance_host(self):
        self.host = instance.InstanceHost(self.service.store.data_dir)

        def beat():
            self.host.heartbeat()
            self._after(1000, beat)

        def poll():
            for req in self.host.take_requests():
                try:
                    self.handle_request(req.get("path"), req.get("line"), req.get("select"))
                except Exception as exc:  # 單一請求失敗不影響視窗
                    messagebox.showerror("開啟失敗", str(exc), parent=self.root)
            self._after(400, poll)

        beat()
        poll()

    # ---------------------------------------------------------------- 新增／編輯
    def _current_selection(self):
        return self.viewer.get_selection() if self.viewer else None

    def add_note(self):
        if self.popup:
            self.popup.lift()
            self.popup.comment.focus_set()
            return None
        sel = self._current_selection()
        if sel is None:
            messagebox.showinfo("新增註解", "請先在左側反白一段文字或選取儲存格。", parent=self.root)
            return None
        try:
            anchor, excerpt = self.service.preview(sel)  # 先保存選取範圍
        except SelectionError as exc:
            messagebox.showinfo("新增註解", str(exc), parent=self.root)
            return None
        self.viewer.mark_pending(sel)                    # 焦點移走前，先把選取標成保留色
        near = self.viewer.screen_point(sel)

        def on_save(comment, tags):
            try:
                ann = self.service.add(anchor, excerpt, comment, tags)
            except (StoreError, SelectionError) as exc:
                messagebox.showerror("儲存失敗", str(exc), parent=self.popup)
                return False
            self.selected_card = ann.id
            return True

        self.popup = NotePopup(self.root, "新增註解", excerpt, "", near, on_save, self._popup_closed,
                               known_tags=self.service.known_tags(), color_of=self.service.store.tag_color)
        return self.popup

    def edit_note(self, ann_id: str):
        if self.popup:
            self.popup.lift()
            return None
        view = self.service.view(ann_id)
        if not view:
            return None
        ann = view.annotation
        near = (self.root.winfo_pointerx() - 200, self.root.winfo_pointery() + 10)

        def on_save(comment, tags):
            try:
                self.service.edit_comment(ann_id, comment, tags, seen=ann)
            except (StoreError, SelectionError) as exc:
                messagebox.showerror("儲存失敗", str(exc), parent=self.popup)
                return False
            return True

        self.popup = NotePopup(self.root, "編輯註解", ann.original_excerpt, ann.comment, near,
                               on_save, self._popup_closed, initial_tags=ann.tags,
                               known_tags=self.service.known_tags(), color_of=self.service.store.tag_color)
        return self.popup

    def _popup_closed(self):
        self.popup = None
        if self.viewer:
            self.viewer.mark_pending(None)
        self.refresh_cards()
        self._refresh_all_notes()

    def _refresh_all_notes(self):
        if self.all_notes is not None and self.all_notes.winfo_exists():
            self.all_notes.refresh()
        for key in ("orphans",):
            w = self.windows.get(key)
            if w is not None and w.winfo_exists():
                w.refresh()

    def toggle_resolved(self, ann_id: str, resolved: bool):
        try:
            self.service.set_resolved(ann_id, resolved)
        except StoreError as exc:
            messagebox.showerror("儲存失敗", str(exc), parent=self.root)
        self.refresh_cards()
        self._refresh_all_notes()

    def rebind(self, ann_id: str):
        sel = self._current_selection()
        if sel is None:
            messagebox.showinfo("重新綁定", "請先在左側選取新的位置（反白文字或選取儲存格），再按「重新綁定」。",
                                parent=self.root)
            return
        try:
            _, excerpt = self.service.preview(sel)
        except SelectionError as exc:
            messagebox.showinfo("重新綁定", str(exc), parent=self.root)
            return
        if not messagebox.askyesno("重新綁定", f"要把這則註記改綁到下列內容嗎？\n\n{excerpt[:500]}\n\n"
                                   "留言、處理狀態與最初摘錄都會保留。", parent=self.root):
            return
        try:
            self.service.rebind(ann_id, sel)
        except (StoreError, SelectionError) as exc:
            messagebox.showerror("重新綁定失敗", str(exc), parent=self.root)
            return
        self.selected_card = ann_id
        self.refresh_cards()
        self._refresh_all_notes()

    def delete(self, ann_id: str):
        if not messagebox.askyesno("刪除註記", "確定要刪除這則註記嗎？\n刪除前會自動備份，可從「備份與還原」救回。",
                                   parent=self.root):
            return
        try:
            self.service.delete(ann_id)
        except StoreError as exc:
            messagebox.showerror("刪除失敗", str(exc), parent=self.root)
        self.refresh_cards()
        self._refresh_all_notes()

    def copy_location(self, view) -> str:
        """把「路徑:行號」放到剪貼簿，可貼到 Notepad++ 等編輯器跳轉。"""
        text = view.copy_text or (view.annotation.doc_path or view.annotation.doc_key)
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.status_var.set(f"已複製位置：{text}")
        return text

    # ---------------------------------------------------------------- 快捷鍵動作
    def focus_search(self):
        self.card_search.focus()

    def _shown_views(self):
        return getattr(self, "_shown", [])

    def next_card(self, step: int = 1):
        views = [v for v in self._shown_views() if v.resolution.locatable] or self._shown_views()
        if not views:
            return
        ids = [v.annotation.id for v in views]
        if self.selected_card in ids:
            i = (ids.index(self.selected_card) + step) % len(ids)
        else:
            i = 0 if step > 0 else len(ids) - 1
        self.jump_to(ids[i])

    def toggle_selected_resolved(self):
        if self.popup:
            return
        v = self.service.view(self.selected_card) if self.selected_card else None
        if v:
            self.toggle_resolved(v.annotation.id, v.annotation.status != STATUS_RESOLVED)

    def copy_selected_location(self):
        v = self.service.view(self.selected_card) if self.selected_card else None
        if v:
            self.copy_location(v)

    # ---------------------------------------------------------------- 其他視窗
    def show_all_notes(self, tags: list[str] | None = None) -> "AllNotesWindow":
        if self.all_notes is None or not self.all_notes.winfo_exists():
            self.all_notes = AllNotesWindow(self)
        if tags is not None:
            self.all_notes.set_filter(tags)
        else:
            self.all_notes.refresh()
        self.all_notes.lift()
        return self.all_notes

    def _window(self, key: str, factory):
        w = self.windows.get(key)
        if w is None or not w.winfo_exists():
            w = factory()
            self.windows[key] = w
        else:
            if hasattr(w, "refresh"):
                w.refresh()
        w.lift()
        return w

    def show_orphans(self):
        from .windows import OrphanWindow
        return self._window("orphans", lambda: OrphanWindow(self))

    def show_relink(self, path: str | None = None):
        from .windows import RelinkWindow
        w = self._window("relink", lambda: RelinkWindow(self))
        if path:
            w.preselect(path)
        return w

    def show_tags(self):
        from .windows import TagManagerWindow
        return self._window("tags", lambda: TagManagerWindow(self))

    def show_backups(self):
        from .windows import BackupWindow
        return self._window("backups", lambda: BackupWindow(self))

    def show_shortcuts(self):
        from .windows import ShortcutsWindow
        return self._window("shortcuts", lambda: ShortcutsWindow(self))

    def data_changed(self):
        """其他視窗改了註記（搬移、還原、改標籤）後，主畫面與清單一起更新。"""
        try:
            self.service.store.reload()
        except StoreError:
            pass
        self._show_store_state()
        self.refresh_cards()
        if self.all_notes is not None and self.all_notes.winfo_exists():
            self.all_notes.refresh()

    def open_and_jump(self, path: str, ann_id: str) -> bool:
        if not self.resolve_unsaved("開啟其他文件"):
            return False
        if self.service.doc_key != normalize_path(path) or self.service.loaded is None:
            if not self.open_path(path):
                return False
        else:
            self.open_path(self.service.doc_path)  # 重新讀取，確保是最新內容
        self.bring_to_front()
        return self.jump_to(ann_id)

    # ---------------------------------------------------------------- 定位
    def focus_card(self, ann_id: str):
        self.selected_card = ann_id
        self.refresh_cards()

    def jump_to(self, ann_id: str) -> bool:
        view = self.service.view(ann_id)
        self.selected_card = ann_id
        if not view or not self.viewer or not view.resolution.locatable:
            if self.viewer:
                self.viewer.highlight(None)  # 不做錯誤高亮
            self.refresh_cards()
            return False
        self.viewer.highlight(view.resolution.selection)
        self.refresh_cards()
        return True

    # ---------------------------------------------------------------- 卡片
    def _on_card_search(self, q: str):
        self.card_query = q
        self.card_limit = CARD_PAGE
        self.refresh_cards()

    def refresh_cards(self):
        inner = self.cards.inner
        for w in inner.winfo_children():
            w.destroy()
        views = self.service.views()
        if self.viewer:
            self.viewer.show_annotations([(v.annotation.id, v.resolution.selection)
                                          for v in views if v.resolution.locatable])
        n_orphan = sum(1 for v in views if not v.resolution.locatable)
        self.count_var.set(f"{len(views)} 則" + (f" · {n_orphan} 則待重新定位" if n_orphan else ""))
        flt = self.card_filter.get()
        shown = [v for v in views if flt == "all"
                 or (flt == "open") == (v.annotation.status != STATUS_RESOLVED)]
        if self.card_query.strip():
            shown = [r[0] for _, r in extras.filter_rows([(v,) for v in shown], self.card_query,
                                                       haystack=lambda r: extras.search_haystack(r[0].annotation, r[0]))]
        self._shown = shown
        if not shown:
            msg = ("沒有符合搜尋的註記。" if self.card_query.strip() else
                   "這份文件還沒有註記。\n反白文字或選取儲存格後按 Ctrl+Alt+M。" if not views else "這個分類沒有註記。")
            tk.Label(inner, text=msg, font=F["ui"], background=T["bg"], foreground=T["sub"],
                     justify="center").pack(pady=30)
        wrap = max(self.cards.canvas.winfo_width() - 60, 260)
        # 卡片是一般 Tk 元件，數量太多會拖慢畫面：先畫前 card_limit 張，其餘按「顯示更多」或用「全部註記」
        limit = getattr(self, "card_limit", CARD_PAGE)
        visible = shown[:limit]
        if self.selected_card and all(v.annotation.id != self.selected_card for v in visible):
            visible = [v for v in shown if v.annotation.id == self.selected_card] + visible
        for v in visible:
            self._card(inner, v, wrap)
        rest = len(shown) - len(visible)
        if rest > 0:
            more = tk.Frame(inner, background=T["bg"])
            more.pack(fill="x", pady=10)
            label(more, f"還有 {rest} 則未顯示", "sub").pack(side="left", padx=8)
            Link(more, f"再顯示 {min(rest, CARD_PAGE)} 則", self._more_cards, font=F["ui"]).pack(side="left", padx=6)
            Link(more, "用全部註記查詢", self.show_all_notes, font=F["ui"]).pack(side="left", padx=6)

    def _more_cards(self):
        self.card_limit = getattr(self, "card_limit", CARD_PAGE) + CARD_PAGE
        self.refresh_cards()

    def _card_menu(self, view, widget):
        ann = view.annotation
        path = ann.doc_path or ann.doc_key
        m = tk.Menu(self.root, tearoff=False)
        m.add_command(label="重新綁定到左側目前選取", command=lambda: self.rebind(ann.id),
                      state="normal" if self.service.loaded is not None else "disabled")
        m.add_command(label="開啟資料夾", command=lambda: open_folder(path) or messagebox.showinfo(
            "開啟資料夾", f"資料夾不存在：\n{os.path.dirname(path)}", parent=self.root))
        m.add_command(label="用預設程式開啟文件", command=lambda: open_with_default(path) or messagebox.showinfo(
            "開啟文件", f"無法開啟：\n{path}", parent=self.root))
        m.add_separator()
        m.add_command(label="刪除", foreground=T["red"], command=lambda: self.delete(ann.id))
        try:
            m.tk_popup(widget.winfo_rootx(), widget.winfo_rooty() + widget.winfo_height())
        finally:
            m.grab_release()

    def _card(self, parent, view, wrap):
        ann, res = view.annotation, view.resolution
        resolved = ann.status == STATUS_RESOLVED
        selected = ann.id == self.selected_card
        fill = T["sel_card"] if selected else T["group"]
        card = RoundedGroup(parent, fill=fill, outline=T["blue"] if selected else "", border=2, pad=10)
        card.pack(fill="x", padx=(0, 6), pady=5)
        body = card.inner
        if self.service.loaded is None:
            state, color = "文件未載入", T["red"]
        else:
            state = res.label
            color = {"ok": T["green"], "relocated": T["blue"], "orphaned": T["red"]}[res.state]
        head = tk.Frame(body, background=fill)
        head.pack(fill="x")
        dot = tk.Canvas(head, width=12, height=12, highlightthickness=0, background=fill)
        dot.create_oval(1, 1, 11, 11, fill=color, outline="")
        dot.pack(side="left", padx=(2, 6))
        label(head, state, "small_b", color=color).pack(side="left")
        if resolved:
            label(head, "已解決", "small", color=T["sub"]).pack(side="left", padx=8)
        more = Link(head, "⋯", None, color=T["sub"], font=(F["family"], 13, "bold"))
        more.command = lambda: self._card_menu(view, more)
        more.pack(side="right", padx=(6, 2))
        loc = view.location_label.replace("目前", "") if view.location else (
            f"原{view.original_location}" if view.original_location else "")
        label(head, loc, "sub").pack(side="right")
        comment = tk.Label(body, text=ann.comment, font=F["body_b"], anchor="w", justify="left", wraplength=wrap,
                           background=fill, foreground=T["resolved_fg"] if resolved else T["text"])
        comment.pack(fill="x", pady=(6, 2), padx=2)
        excerpt = ann.original_excerpt if len(ann.original_excerpt) <= 200 else ann.original_excerpt[:200] + "…"
        tk.Label(body, text=excerpt.replace("\n", " ⏎ "), font=F["code_small"], anchor="w", justify="left",
                 wraplength=wrap, background=fill, foreground=T["sub"]).pack(fill="x", padx=2)
        if res.locatable and res.current_excerpt and res.current_excerpt != ann.original_excerpt:
            cur = res.current_excerpt if len(res.current_excerpt) <= 160 else res.current_excerpt[:160] + "…"
            label(body, f"目前綁定：{cur}", "small", color=T["blue"], anchor="w", justify="left",
                  wraplength=wrap).pack(fill="x", padx=2)
        if not res.locatable and res.reason:
            label(body, res.reason, "small", color=T["red"], anchor="w", justify="left",
                  wraplength=wrap).pack(fill="x", padx=2, pady=(2, 0))
        foot = tk.Frame(body, background=fill)
        foot.pack(fill="x", pady=(8, 0))
        for t in ann.tags:
            chip(foot, t, self.service.store.tag_color(t), command=lambda t=t: self.show_all_notes([t])).pack(
                side="left", padx=(0, 5))
        meta = friendly_time(ann.created_at) + (f" · 改綁 {len(ann.rebind_history)} 次" if ann.rebind_history else "")
        label(foot, meta, "tiny").pack(side="right")
        if selected:
            tk.Frame(body, height=1, background=T["sep"]).pack(fill="x", pady=(10, 4))
            acts = tk.Frame(body, background=fill)
            acts.pack(fill="x")
            items = [("定位", lambda: self.jump_to(ann.id), T["blue"], res.locatable),
                     ("編輯", lambda: self.edit_note(ann.id), T["blue"], True),
                     ("重新開啟" if resolved else "解決", lambda: self.toggle_resolved(ann.id, not resolved),
                      T["green"], True),
                     ("複製位置", lambda: self.copy_location(view), T["blue"], bool(view.copy_text)),
                     ("刪除", lambda: self.delete(ann.id), T["red"], True)]
            for i, (txt, cmd, col, ok) in enumerate(items):
                lk = Link(acts, txt, cmd, color=col, font=F["body"])
                lk.grid(row=0, column=i, sticky="ew", pady=4)
                lk.set_enabled(ok)
                acts.columnconfigure(i, weight=1)
        for w in (card, body, head, comment, foot):
            w.bind("<Button-1>", lambda e, a=ann.id: self.jump_to(a))
        card.bind("<Button-3>", lambda e: self._card_menu(view, more))


# ====================================================================== 進入點

def _enable_dpi_awareness():
    if IS_WINDOWS:
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass


def build_app(data_dir: str | None = None, root: tk.Tk | None = None) -> App:
    store = AnnotationStore(data_dir)
    try:
        store.load()
    except StoreError:
        pass  # App 會顯示紅色警示列，並維持唯讀保護
    root = root or tk.Tk()
    app = App(root, AnnotationService(store))
    if store.writable:
        try:
            store.backup("開啟時")  # 內容和最近一份備份相同就略過
        except StoreError:
            pass
    return app


def main(argv=None):
    parser = argparse.ArgumentParser(description="本機文件旁註")
    parser.add_argument("path", nargs="?", help="要開啟的文件")
    parser.add_argument("--data-dir", help="註記資料夾（預設 %%LOCALAPPDATA%%\\DocSideNotes）")
    parser.add_argument("--line", type=int, help="外部編輯器的游標行號（只當提示）")
    parser.add_argument("--select", help="外部編輯器中選取的文字；開檔後會選好並跳出留言浮窗")
    parser.add_argument("--new-window", action="store_true", help="一律開新視窗，不交給已開著的視窗")
    args = parser.parse_args(argv)
    data_dir = args.data_dir or default_data_dir()
    path = os.path.abspath(args.path) if args.path else None
    if not args.new_window and instance.send_request(
            data_dir, {"path": path, "line": args.line, "select": args.select}):
        return  # 已交給執行中的視窗
    _enable_dpi_awareness()
    app = build_app(data_dir)
    app.start_instance_host()
    if app.service.store.load_error:
        app.root.after(200, lambda: messagebox.showerror("註記檔讀取失敗", app.service.store.load_error,
                                                         parent=app.root))
    if path:
        app.root.after(100, lambda: app.handle_request(path, args.line, args.select))
    app.root.mainloop()
