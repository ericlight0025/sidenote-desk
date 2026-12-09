"""iOS 風格的配色與小元件（純 Tkinter，無外部套件）。

Tkinter 做不到毛玻璃與動畫；圓角、配色、分段控制、開關、圓角搜尋框都用 Canvas 自己畫。
"""
from __future__ import annotations

import sys
import tkinter as tk
from tkinter import ttk, font as tkfont

IS_WINDOWS = sys.platform.startswith("win")

LIGHT = dict(
    name="light", bg="#f2f2f7", bar="#f9f9fb", group="#ffffff", text="#000000", sub="#8e8e93", sep="#e5e5ea",
    blue="#007aff", green="#34c759", orange="#ff9500", red="#ff3b30", purple="#af52de",
    fill="#e3e3e8", seg="#e3e3e8", seg_on="#ffffff", chip="#e5f0ff", chip_fg="#007aff",
    sel_card="#eaf3ff", cur_line="#f5f5f8", ann="#fff1b8", focus="#ffd60a", pending="#cfe3ff",
    text_sel="#b3d4ff", text_sel_fg="#000000", gutter_fg="#c7c7cc", grid="#e5e5ea", grid_hdr="#f7f7f9",
    formula="#0a5bd6", banner="#ffe5e3", banner_fg="#a1150b", hover="#ececf0", pressed="#dcdce2",
    resolved_fg="#8e8e93",
)
DARK = dict(
    name="dark", bg="#000000", bar="#121214", group="#1c1c1e", text="#ffffff", sub="#8e8e93", sep="#38383a",
    blue="#0a84ff", green="#30d158", orange="#ff9f0a", red="#ff453a", purple="#bf5af2",
    fill="#2c2c2e", seg="#2c2c2e", seg_on="#636366", chip="#0a2a4d", chip_fg="#64a8ff",
    sel_card="#1a2a40", cur_line="#242426", ann="#4d4318", focus="#8a6d00", pending="#1f3d66",
    text_sel="#264f78", text_sel_fg="#ffffff", gutter_fg="#5a5a5e", grid="#2f2f32", grid_hdr="#232325",
    formula="#64a8ff", banner="#3d1412", banner_fg="#ff9d97", hover="#2a2a2d", pressed="#3a3a3d",
    resolved_fg="#8e8e93",
)

T: dict = dict(LIGHT)   # 目前配色（整個程式共用）
F: dict = {}            # 目前字型


def set_theme(name: str) -> None:
    T.clear()
    T.update(DARK if name == "dark" else LIGHT)


def init_fonts(root) -> None:
    fams = set(tkfont.families(root))
    ui = next((f for f in ("Microsoft JhengHei UI", "Microsoft JhengHei", "PingFang TC", "Noto Sans CJK TC",
                           "Noto Sans TC", "WenQuanYi Zen Hei") if f in fams), "TkDefaultFont")
    mono = next((f for f in ("Consolas", "Cascadia Mono", "Menlo", "WenQuanYi Zen Hei Mono", "DejaVu Sans Mono")
                 if f in fams), "TkFixedFont")
    F.update(
        ui=(ui, 10), ui_b=(ui, 10, "bold"), small=(ui, 9), small_b=(ui, 9, "bold"), tiny=(ui, 8),
        body=(ui, 11), body_b=(ui, 12, "bold"), title=(ui, 13, "bold"), large=(ui, 20, "bold"),
        doc=(ui, 11), code=(mono, 11), code_small=(mono, 9), mono=mono, family=ui,
    )


def style_ttk(root) -> None:
    """ttk 元件（清單、捲軸、下拉選單）套用目前配色。"""
    st = ttk.Style(root)
    try:
        st.theme_use("clam")
    except tk.TclError:
        pass
    st.configure(".", background=T["bg"], foreground=T["text"], font=F["ui"])
    st.configure("TFrame", background=T["bg"])
    st.configure("Group.TFrame", background=T["group"])
    st.configure("TLabel", background=T["bg"], foreground=T["text"])
    st.configure("Treeview", background=T["group"], fieldbackground=T["group"], foreground=T["text"],
                 rowheight=30, borderwidth=0, font=F["ui"])
    st.configure("Treeview.Heading", background=T["bar"], foreground=T["sub"], relief="flat", font=F["small_b"],
                 borderwidth=0, padding=(6, 6), anchor="w")
    st.map("Treeview.Heading", background=[("active", T["hover"])])
    st.map("Treeview", background=[("selected", T["blue"])], foreground=[("selected", "#ffffff")])
    for o, stick in (("Vertical", "ns"), ("Horizontal", "ew")):
        st.layout(f"{o}.TScrollbar", [(f"{o}.Scrollbar.trough", {"sticky": stick, "children": [
            (f"{o}.Scrollbar.thumb", {"expand": "1", "sticky": "nswe"})]})])
        st.configure(f"{o}.TScrollbar", background=T["fill"], troughcolor=T["group"], borderwidth=0,
                     bordercolor=T["group"], lightcolor=T["fill"], darkcolor=T["fill"], gripcount=0,
                     relief="flat", arrowsize=9)
        st.map(f"{o}.TScrollbar", background=[("active", T["sep"]), ("pressed", T["sub"])],
               lightcolor=[("active", T["sep"])], darkcolor=[("active", T["sep"])])
    st.configure("TCombobox", fieldbackground=T["group"], background=T["group"], foreground=T["text"],
                 arrowcolor=T["blue"], bordercolor=T["sep"], lightcolor=T["group"], darkcolor=T["group"])
    st.map("TCombobox", fieldbackground=[("readonly", T["group"])], foreground=[("readonly", T["text"])])
    st.configure("TSpinbox", fieldbackground=T["group"], foreground=T["text"], background=T["group"],
                 arrowcolor=T["blue"], bordercolor=T["sep"])
    st.configure("TPanedwindow", background=T["bg"])
    st.configure("Sash", sashthickness=10, background=T["bg"])
    root.option_add("*Menu.background", T["group"])
    root.option_add("*Menu.foreground", T["text"])
    root.option_add("*Menu.activeBackground", T["blue"])
    root.option_add("*Menu.activeForeground", "#ffffff")
    root.option_add("*Menu.relief", "flat")
    root.option_add("*Menu.font", F["ui"])
    root.option_add("*Listbox.background", T["group"])
    root.option_add("*Listbox.foreground", T["text"])
    root.option_add("*Listbox.selectBackground", T["blue"])
    root.option_add("*Listbox.selectForeground", "#ffffff")
    root.option_add("*Listbox.relief", "flat")


def round_rect(c: tk.Canvas, x1, y1, x2, y2, r, **kw):
    r = max(0, min(r, (x2 - x1) / 2, (y2 - y1) / 2))
    pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2,
           x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
    return c.create_polygon(pts, smooth=True, **kw)


class Pill(tk.Canvas):
    """圓角按鈕。kind：primary（實心藍）、danger（實心紅）、success（實心綠）、plain（白底藍字）。"""

    def __init__(self, master, text: str, command=None, kind: str = "primary", font=None, padx: int = 16,
                 height: int = 32, bg: str | None = None):
        self._bg = bg or _bg_of(master)
        super().__init__(master, height=height, highlightthickness=0, bd=0, background=self._bg, cursor="hand2")
        self.text, self.command, self.kind = text, command, kind
        self._font = font or F["ui_b"]
        w = tkfont.Font(font=self._font).measure(text) + padx * 2
        self.configure(width=w)
        self._pw, self._ph = w, height
        self._enabled = True
        self._state = "normal"
        self._draw()
        self.bind("<Enter>", lambda e: self._set("hover"))
        self.bind("<Leave>", lambda e: self._set("normal"))
        self.bind("<ButtonPress-1>", lambda e: self._set("pressed"))
        self.bind("<ButtonRelease-1>", self._release)

    def _colors(self):
        base = {"primary": T["blue"], "danger": T["red"], "success": T["green"]}.get(self.kind)
        if base:
            fill, fg, outline = base, "#ffffff", ""
            if self._state == "hover":
                fill = _shade(base, 0.9)
            elif self._state == "pressed":
                fill = _shade(base, 0.78)
        else:
            fill = {"hover": T["hover"], "pressed": T["pressed"]}.get(self._state, T["group"])
            fg, outline = T["blue"], T["sep"]
        if not self._enabled:
            fill, fg = T["fill"], T["sub"]
        return fill, fg, outline

    def _draw(self):
        self.delete("all")
        fill, fg, outline = self._colors()
        round_rect(self, 1, 1, self._pw - 1, self._ph - 1, 10, fill=fill, outline=outline)
        self.create_text(self._pw / 2, self._ph / 2, text=self.text, fill=fg, font=self._font)

    def _set(self, state):
        self._state = state
        self._draw()

    def _release(self, event):
        inside = 0 <= event.x <= self._pw and 0 <= event.y <= self._ph
        self._set("hover" if inside else "normal")
        if inside and self._enabled and self.command:
            self.command()

    def invoke(self):
        if self._enabled and self.command:
            self.command()

    def set_enabled(self, on: bool):
        self._enabled = on
        self.configure(cursor="hand2" if on else "arrow")
        self._draw()

    def set_text(self, text: str, padx: int = 16):
        self.text = text
        self._pw = tkfont.Font(font=self._font).measure(text) + padx * 2
        self.configure(width=self._pw)
        self._draw()


class Link(tk.Label):
    """iOS 導覽列的文字按鈕（藍字，無框）。"""

    def __init__(self, master, text: str, command=None, color: str | None = None, font=None, bg=None, **kw):
        self._color = color or T["blue"]
        super().__init__(master, text=text, foreground=self._color, background=bg or _bg_of(master),
                         font=font or F["body"], cursor="hand2", **kw)
        self.command = command
        self._enabled = True
        self.bind("<Enter>", lambda e: self._enabled and self.configure(foreground=_shade(self._color, 0.75)))
        self.bind("<Leave>", lambda e: self._enabled and self.configure(foreground=self._color))
        self.bind("<Button-1>", lambda e: self.invoke())

    def invoke(self):
        if self._enabled and self.command:
            self.command()

    def set_enabled(self, on: bool):
        self._enabled = on
        self.configure(foreground=self._color if on else T["sub"], cursor="hand2" if on else "arrow")


class Segmented(tk.Canvas):
    """分段控制（例如 未解決／全部／已解決）。"""

    def __init__(self, master, options: list[tuple[str, str]], variable: tk.StringVar, command=None,
                 width: int = 300, height: int = 30, bg=None):
        super().__init__(master, width=width, height=height, highlightthickness=0, bd=0,
                         background=bg or _bg_of(master), cursor="hand2")
        self.options, self.var, self.command = options, variable, command
        self._pw, self._ph = width, height
        self.bind("<Configure>", lambda e: self._resize(e.width))
        self.bind("<Button-1>", self._click)
        self._draw()

    def _resize(self, w):
        if w > 10 and w != self._pw:
            self._pw = w
            self._draw()

    def _draw(self):
        self.delete("all")
        w, h, n = self._pw, self._ph, len(self.options)
        round_rect(self, 0, 0, w, h, 9, fill=T["seg"], outline="")
        sw = w / n
        for i, (value, label) in enumerate(self.options):
            on = self.var.get() == value
            if on:
                round_rect(self, i * sw + 2, 2, (i + 1) * sw - 2, h - 2, 7, fill=T["seg_on"], outline="")
            self.create_text(i * sw + sw / 2, h / 2, text=label, fill=T["text"],
                             font=F["small_b"] if on else F["small"])

    def _click(self, event):
        i = int(event.x // (self._pw / len(self.options)))
        i = max(0, min(i, len(self.options) - 1))
        self.var.set(self.options[i][0])
        self._draw()
        if self.command:
            self.command()

    def refresh(self):
        self._draw()


class Switch(tk.Canvas):
    """iOS 開關。"""

    def __init__(self, master, variable: tk.BooleanVar, command=None, bg=None):
        super().__init__(master, width=46, height=28, highlightthickness=0, bd=0,
                         background=bg or _bg_of(master), cursor="hand2")
        self.var, self.command = variable, command
        self.bind("<Button-1>", self._toggle)
        self._draw()

    def _draw(self):
        self.delete("all")
        on = bool(self.var.get())
        round_rect(self, 1, 2, 45, 26, 12, fill=T["green"] if on else T["fill"], outline="")
        cx = 33 if on else 13
        self.create_oval(cx - 10, 4, cx + 10, 24, fill="#ffffff", outline="")

    def _toggle(self, event=None):
        self.var.set(not self.var.get())
        self._draw()
        if self.command:
            self.command()


class SearchField(tk.Frame):
    """圓角灰底搜尋框；on_change 會在停止打字 200ms 後呼叫。"""

    def __init__(self, master, placeholder: str = "搜尋", on_change=None, bg=None, width: int = 300):
        parent_bg = bg or _bg_of(master)
        super().__init__(master, background=parent_bg)
        self.canvas = tk.Canvas(self, height=34, width=width, highlightthickness=0, bd=0, background=parent_bg)
        self.canvas.pack(fill="x")
        self.var = tk.StringVar()
        self.entry = tk.Entry(self.canvas, textvariable=self.var, relief="flat", bd=0, font=F["body"],
                              background=T["fill"], foreground=T["text"], insertbackground=T["text"],
                              highlightthickness=0)
        self._placeholder = placeholder
        self.ph = tk.Label(self.canvas, text=placeholder, font=F["body"], foreground=T["sub"], background=T["fill"],
                           anchor="w", cursor="xterm")
        self.ph.bind("<Button-1>", lambda e: self.entry.focus_set())
        self._win = None
        self.on_change = on_change
        self._job = None
        self.canvas.bind("<Configure>", lambda e: self._draw(e.width))
        self.var.trace_add("write", lambda *a: self._changed())
        self._draw(width)

    def _draw(self, w):
        c = self.canvas
        c.delete("bg")
        round_rect(c, 0, 0, w, 34, 10, fill=T["fill"], outline="", tags="bg")
        c.create_text(14, 17, text="⌕", fill=T["sub"], font=(F["family"], 13), anchor="w", tags="bg")
        c.tag_lower("bg")
        if self._win is None:
            self._win = c.create_window(34, 17, window=self.entry, anchor="w", width=max(w - 70, 40))
        else:
            c.itemconfigure(self._win, width=max(w - 70, 40))
        c.delete("clear")
        if not self.var.get():
            self.ph.place(x=36, y=17, anchor="w", width=max(w - 72, 40))
        else:
            self.ph.place_forget()
            c.create_text(w - 16, 17, text="✕", fill=T["sub"], font=F["small"], tags="clear")
            c.tag_bind("clear", "<Button-1>", lambda e: self.clear())
        self._width = w

    def _changed(self):
        self._draw(getattr(self, "_width", 300))
        if self._job:
            try:
                self.after_cancel(self._job)
            except tk.TclError:
                pass
        if self.on_change:
            self._job = self.after(200, self._fire)

    def _fire(self):
        self._job = None
        if self.on_change:
            self.on_change(self.get())

    def get(self) -> str:
        return self.var.get()

    def set(self, value: str, fire: bool = True):
        self.var.set(value)
        if fire and self._job:
            self.after_cancel(self._job)
            self._fire()

    def clear(self):
        self.set("")

    def focus(self):
        self.entry.focus_set()
        self.entry.select_range(0, "end")


class RoundedGroup(tk.Canvas):
    """圓角白底區塊（iOS 的 inset grouped list）。內容放在 .inner，高度跟著內容走。"""

    def __init__(self, master, radius: int = 14, fill: str | None = None, outline: str = "", border: int = 1,
                 pad: int = 0, bg=None):
        super().__init__(master, highlightthickness=0, bd=0, background=bg or _bg_of(master), height=10)
        self.fill = fill or T["group"]
        self.outline, self.border, self.radius, self.pad = outline, border, radius, pad
        self.inner = tk.Frame(self, background=self.fill)
        self._win = self.create_window(pad + 2, pad + 2, window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", lambda e: self._fit())
        self.bind("<Configure>", lambda e: self._fit())

    def _fit(self):
        try:
            w = self.winfo_width()
            if w <= 1:
                return
            self.itemconfigure(self._win, width=w - 2 * self.pad - 4)
            h = self.inner.winfo_reqheight() + 2 * self.pad + 4
            if int(self.cget("height")) != h:
                self.configure(height=h)
            self.delete("bg")
            round_rect(self, 1, 1, w - 1, h - 1, self.radius, fill=self.fill, outline=self.outline,
                       width=self.border, tags="bg")
            self.tag_lower("bg")
        except tk.TclError:
            pass

    def set_style(self, fill=None, outline=None, border=None):
        if fill:
            self.fill = fill
            self.inner.configure(background=fill)
        if outline is not None:
            self.outline = outline
        if border is not None:
            self.border = border
        self._fit()


def chip(master, text: str, color: str | None = None, command=None, bg=None, on: bool = False):
    """標籤小膠囊。color 為標籤顏色（沒有就用預設藍）。"""
    c = tk.Canvas(master, highlightthickness=0, bd=0, background=bg or _bg_of(master), height=22,
                  cursor="hand2" if command else "arrow")
    fnt = F["small_b"] if on else F["small"]
    w = tkfont.Font(font=fnt).measure(text) + (26 if color else 18)
    c.configure(width=w)
    if on:
        fill, fg = (color or T["blue"]), "#ffffff"
    else:
        fill, fg = (_tint(color, 0.18) if color else T["chip"]), (color or T["chip_fg"])
    round_rect(c, 0, 1, w, 21, 10, fill=fill, outline="")
    x = 9
    if color:
        c.create_oval(x - 1, 8, x + 7, 16, fill="#ffffff" if on else color, outline="")
        x += 11
    c.create_text(x, 11, text=text, fill=fg, font=fnt, anchor="w")
    if command:
        c.bind("<Button-1>", lambda e: command())
    return c


def _bg_of(w) -> str:
    try:
        return w.cget("background")
    except tk.TclError:
        return T["bg"]


def _hex(c: str) -> tuple[int, int, int]:
    c = c.lstrip("#")
    return int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)


def _shade(color: str, f: float) -> str:
    r, g, b = _hex(color)
    return "#%02x%02x%02x" % (int(r * f), int(g * f), int(b * f))


def _tint(color: str, alpha: float) -> str:
    """把 color 以 alpha 疊在目前背景色（卡片底）上。"""
    r, g, b = _hex(color)
    br, bg_, bb = _hex(T["group"])
    return "#%02x%02x%02x" % (int(br + (r - br) * alpha), int(bg_ + (g - bg_) * alpha), int(bb + (b - bb) * alpha))


def themed_text(master, **kw) -> tk.Text:
    opts = dict(background=T["group"], foreground=T["text"], insertbackground=T["text"], relief="flat",
                highlightthickness=1, highlightbackground=T["sep"], highlightcolor=T["blue"],
                selectbackground=T["text_sel"], selectforeground=T["text_sel_fg"], font=F["body"],
                padx=8, pady=6, bd=0)
    opts.update(kw)
    return tk.Text(master, **opts)


def themed_entry(master, **kw) -> tk.Entry:
    opts = dict(background=T["group"], foreground=T["text"], insertbackground=T["text"], relief="flat",
                highlightthickness=1, highlightbackground=T["sep"], highlightcolor=T["blue"], font=F["body"],
                bd=4)
    opts.update(kw)
    return tk.Entry(master, **opts)


def label(master, text="", kind="body", color=None, bg=None, **kw) -> tk.Label:
    fonts = {"body": F["body"], "bold": F["body_b"], "sub": F["small"], "small": F["small"], "tiny": F["tiny"],
             "title": F["title"], "large": F["large"], "ui": F["ui"], "ui_b": F["ui_b"], "small_b": F["small_b"]}
    default_color = T["sub"] if kind in ("sub", "tiny") else T["text"]
    return tk.Label(master, text=text, font=fonts.get(kind, F["body"]), foreground=color or default_color,
                    background=bg or _bg_of(master), **kw)


def separator(master, bg=None, padx=0):
    f = tk.Frame(master, height=1, background=T["sep"])
    f.pack(fill="x", padx=padx)
    return f
