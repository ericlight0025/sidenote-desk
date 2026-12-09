"""定位邏輯：建立定位資料（anchor），並在文件改版後判斷註記該落在哪裡。

原則：只有證據能辨認「唯一」位置時才自動重定位；否則一律回報「待重新定位」，
絕不只憑舊行號、舊段落編號或舊座標就把註記貼到別處。
"""
from __future__ import annotations

from dataclasses import dataclass

from .readers import FlowDocument, WorkbookDocument, Sheet, range_name

CONTEXT_CHARS = 40          # 前後文各保留的字元數
EXCERPT_MAX_CELLS = 400     # 存入 anchor 的儲存格上限

STATE_OK = "ok"                 # 原位核對無誤
STATE_RELOCATED = "relocated"   # 文件改版，已依內容找到唯一新位置
STATE_ORPHANED = "orphaned"     # 待重新定位

STATE_LABELS = {
    STATE_OK: "已定位",
    STATE_RELOCATED: "已自動重新定位",
    STATE_ORPHANED: "待重新定位",
}


class SelectionError(ValueError):
    """選取範圍無效（空白、超出範圍、太大等）。"""


@dataclass(frozen=True)
class TextSelection:
    start: int
    end: int


@dataclass(frozen=True)
class CellSelection:
    sheet: str
    r1: int
    c1: int
    r2: int
    c2: int

    def normalized(self) -> "CellSelection":
        return CellSelection(self.sheet, min(self.r1, self.r2), min(self.c1, self.c2),
                             max(self.r1, self.r2), max(self.c1, self.c2))


@dataclass
class Resolution:
    state: str
    reason: str = ""
    selection: TextSelection | CellSelection | None = None
    current_excerpt: str = ""

    @property
    def label(self) -> str:
        return STATE_LABELS[self.state]

    @property
    def locatable(self) -> bool:
        return self.state in (STATE_OK, STATE_RELOCATED) and self.selection is not None


# ================================================================ 文字（純文字與 Word）

def make_text_anchor(doc: FlowDocument, sel: TextSelection, doc_hash: str) -> tuple[dict, str]:
    start, end = sel.start, sel.end
    if not (0 <= start < end <= len(doc.text)):
        raise SelectionError("請先反白一段文字。")
    exact = doc.text[start:end]
    if not exact.strip():
        raise SelectionError("選取的內容只有空白，請反白實際文字。")
    b1 = doc.block_index_at(start)
    b2 = doc.block_index_at(max(start, end - 1))
    anchor = {
        "type": "text",
        "doc_kind": doc.kind,
        "doc_hash": doc_hash,
        "start": start,
        "end": end,
        "exact": exact,
        "prefix": doc.text[max(0, start - CONTEXT_CHARS):start],
        "suffix": doc.text[end:end + CONTEXT_CHARS],
        "occurrences": len(_find_all(doc.text, exact)),
        # 「前文＋原文＋後文」整段在建立當時出現幾次；只有 1 次時，改版後才可走快速路徑
        "context_occurrences": len(_find_all(doc.text, doc.text[max(0, start - CONTEXT_CHARS):end + CONTEXT_CHARS])),
        "block_hint": b1,
        "block_hint_end": b2,
        "location_hint": _block_range_label(doc, b1, b2),
    }
    return anchor, exact


def _block_range_label(doc: FlowDocument, b1: int, b2: int) -> str:
    if b1 == b2:
        return doc.blocks[b1].label
    return f"{doc.blocks[b1].label}～{doc.blocks[b2].label}"


def _common_suffix_len(a: str, b: str) -> int:
    n = 0
    while n < len(a) and n < len(b) and a[-1 - n] == b[-1 - n]:
        n += 1
    return n


def _common_prefix_len(a: str, b: str) -> int:
    n = 0
    while n < len(a) and n < len(b) and a[n] == b[n]:
        n += 1
    return n


def _find_all(text: str, needle: str) -> list[int]:
    out, i = [], text.find(needle)
    while i != -1:
        out.append(i)
        i = text.find(needle, i + 1)
    return out


def resolve_text(anchor: dict, doc: FlowDocument, doc_hash: str) -> Resolution:
    exact = anchor["exact"]
    start, end = anchor["start"], anchor["end"]
    # 1) 原檔未變：使用原定位，但仍核對該位置內容
    if doc_hash == anchor.get("doc_hash") and doc.text[start:end] == exact:
        return Resolution(STATE_OK, "", TextSelection(start, end), exact)
    # 2) 改版：依所選文字與前後文尋找唯一位置
    prefix0, suffix0 = anchor.get("prefix", ""), anchor.get("suffix", "")
    if (prefix0 or suffix0) and anchor.get("context_occurrences") == 1:
        # 快速路徑：「前文＋原文＋後文」整段只出現一次，就是同一處（大型檔案中重複片段很多時可省下大量比對）
        full_hits = _find_all(doc.text, prefix0 + exact + suffix0)
        if len(full_hits) == 1:
            h = full_hits[0] + len(prefix0)
            return Resolution(STATE_OK if h == start else STATE_RELOCATED, "", TextSelection(h, h + len(exact)), exact)
    hits = _find_all(doc.text, exact)
    if not hits:
        return Resolution(STATE_ORPHANED, "原文已被改寫或刪除，找不到相同內容。")
    prefix, suffix = anchor.get("prefix", ""), anchor.get("suffix", "")
    full = len(prefix) + len(suffix)
    if len(hits) == 1 and anchor.get("occurrences", 1) <= 1:
        # 原本就唯一、現在也唯一：視為同一處
        h = hits[0]
        return Resolution(STATE_OK if h == start else STATE_RELOCATED, "", TextSelection(h, h + len(exact)), exact)
    scored = []
    for h in hits:
        before = doc.text[max(0, h - len(prefix)):h]
        after = doc.text[h + len(exact):h + len(exact) + len(suffix)]
        score = _common_suffix_len(before, prefix) + _common_prefix_len(after, suffix)
        scored.append((score, h))
    scored.sort(reverse=True)
    best = scored[0]
    second = scored[1] if len(scored) > 1 else (-1, -1)
    # 原文重複出現時，候選必須：前後文幾乎完全吻合，且明顯勝過次佳者
    if (full > 0 and best[0] >= max(1, int(full * 0.8))
            and best[0] - max(second[0], 0) >= min(8, full) and best[0] > second[0]):
        h = best[1]
        return Resolution(STATE_OK if h == start else STATE_RELOCATED, "", TextSelection(h, h + len(exact)), exact)
    if len(hits) == 1:
        return Resolution(STATE_ORPHANED, "原文曾重複出現，目前只剩一處但前後文不吻合，無法確定是否為同一處。")
    return Resolution(STATE_ORPHANED, f"文件中有 {len(hits)} 處相同內容，無法確定是哪一處。")


# ================================================================ Excel

def _range_keys(sheet: Sheet, r1: int, c1: int, r2: int, c2: int) -> list[list[str]]:
    return [[sheet.key(r, c) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]


def _range_detail(sheet: Sheet, r1: int, c1: int, r2: int, c2: int) -> list[list[dict]]:
    rows = []
    for r in range(r1, r2 + 1):
        row = []
        for c in range(c1, c2 + 1):
            cell = sheet.cells.get((r, c))
            row.append({"value": cell.value if cell else "", "formula": cell.formula if cell else ""})
        rows.append(row)
    return rows


def _header_row(sheet: Sheet, r1: int, c1: int, c2: int) -> int | None:
    """選取列上方、在選取欄位中最早出現內容的那一列，當作表頭候選。"""
    for r in range(1, r1):
        if any(sheet.key(r, c) for c in range(c1, c2 + 1)):
            return r
    return None


def _context(sheet: Sheet, r1: int, c1: int, r2: int, c2: int) -> dict:
    hr = _header_row(sheet, r1, c1, c2)
    return {
        # 欄表頭：選取欄位上方最近一列有內容的值
        "header": [sheet.key(hr, c) for c in range(c1, c2 + 1)] if hr else [],
        # 列鍵：每一列的 A 欄（若選取不含 A 欄）
        "row_keys": [sheet.key(r, 1) for r in range(r1, r2 + 1)] if c1 > 1 else [],
        # 鄰近值：左邊一欄與上方一列
        "left": [sheet.key(r, c1 - 1) for r in range(r1, r2 + 1)] if c1 > 1 else [],
        "above": [sheet.key(r1 - 1, c) for c in range(c1, c2 + 1)] if r1 > 1 else [],
    }


def find_range_candidates(sheet: Sheet, keys: list[list[str]]) -> list[tuple[int, int]]:
    """找出工作表中內容與形狀完全相同的所有範圍（回傳左上角）。"""
    rows, cols = len(keys), len(keys[0])
    pivot = next(((i, j) for i, row in enumerate(keys) for j, k in enumerate(row) if k), None)
    if pivot is None:
        return []
    pi, pj = pivot
    out = []
    for r, c in sheet.positions_of(keys[pi][pj]):
        top, left = r - pi, c - pj
        if top >= 1 and left >= 1 and _range_keys(sheet, top, left, top + rows - 1, left + cols - 1) == keys:
            out.append((top, left))
    return sorted(out)


def cell_excerpt(sheet: Sheet, sel: CellSelection) -> str:
    lines = [f"{sheet.name}!{range_name(sel.r1, sel.c1, sel.r2, sel.c2)}"]
    shown = 0
    for r in range(sel.r1, sel.r2 + 1):
        parts = []
        for c in range(sel.c1, sel.c2 + 1):
            cell = sheet.cells.get((r, c))
            if cell and cell.formula:
                parts.append(f"{cell.value}（={cell.formula}）" if cell.value else f"={cell.formula}")
            else:
                parts.append(cell.value if cell else "")
            shown += 1
        lines.append("\t".join(parts))
        if shown >= EXCERPT_MAX_CELLS:
            lines.append("…")
            break
    return "\n".join(lines)


def make_cell_anchor(doc: WorkbookDocument, sel: CellSelection, doc_hash: str) -> tuple[dict, str]:
    sel = sel.normalized()
    sheet = doc.sheet(sel.sheet)
    if sheet is None:
        raise SelectionError("找不到所選工作表。")
    if sel.r1 < 1 or sel.c1 < 1:
        raise SelectionError("請先選取儲存格。")
    n_cells = (sel.r2 - sel.r1 + 1) * (sel.c2 - sel.c1 + 1)
    if n_cells > EXCERPT_MAX_CELLS:
        raise SelectionError(f"選取範圍太大（{n_cells} 格），目前上限 {EXCERPT_MAX_CELLS} 格。")
    keys = _range_keys(sheet, sel.r1, sel.c1, sel.r2, sel.c2)
    anchor = {
        "type": "cells",
        "doc_kind": "xlsx",
        "doc_hash": doc_hash,
        "sheet": sel.sheet,
        "r1": sel.r1, "c1": sel.c1, "r2": sel.r2, "c2": sel.c2,
        "rows": sel.r2 - sel.r1 + 1,
        "cols": sel.c2 - sel.c1 + 1,
        "keys": keys,
        "cells": _range_detail(sheet, sel.r1, sel.c1, sel.r2, sel.c2),
        "context": _context(sheet, sel.r1, sel.c1, sel.r2, sel.c2),
        "occurrences": len(find_range_candidates(sheet, keys)) if any(k for row in keys for k in row) else 0,
        "location_hint": f"{sel.sheet}!{range_name(sel.r1, sel.c1, sel.r2, sel.c2)}",
    }
    return anchor, cell_excerpt(sheet, sel)


def _context_score(sheet: Sheet, anchor: dict, r1: int, c1: int) -> tuple[int, int]:
    """回傳 (吻合項數, 可比對項數)。"""
    rows, cols = anchor["rows"], anchor["cols"]
    ctx = _context(sheet, r1, c1, r1 + rows - 1, c1 + cols - 1)
    want = anchor.get("context", {})
    hit = total = 0
    for name in ("header", "row_keys", "left", "above"):
        w = want.get(name) or []
        if not any(w):
            continue
        total += 1
        if ctx.get(name) == w:
            hit += 1
    return hit, total


def resolve_cells(anchor: dict, doc: WorkbookDocument, doc_hash: str) -> Resolution:
    sheet = doc.sheet(anchor["sheet"])
    if sheet is None:
        return Resolution(STATE_ORPHANED, f"工作表「{anchor['sheet']}」已不存在。")
    keys = anchor["keys"]
    rows, cols = anchor["rows"], anchor["cols"]
    r1, c1 = anchor["r1"], anchor["c1"]

    def matches(r: int, c: int) -> bool:
        return _range_keys(sheet, r, c, r + rows - 1, c + cols - 1) == keys

    def sel_at(r: int, c: int) -> CellSelection:
        return CellSelection(sheet.name, r, c, r + rows - 1, c + cols - 1)

    # 1) 原檔未變：使用原座標，但核對內容
    if doc_hash == anchor.get("doc_hash") and matches(r1, c1):
        s = sel_at(r1, c1)
        return Resolution(STATE_OK, "", s, cell_excerpt(sheet, s))
    # 2) 改版：以內容 + 形狀 + 表頭／鄰近值找唯一範圍
    if not any(k for row in keys for k in row):
        return Resolution(STATE_ORPHANED, "原選取範圍全為空白，文件改版後無法以內容辨認位置。")
    candidates = find_range_candidates(sheet, keys)
    if not candidates:
        return Resolution(STATE_ORPHANED, "原儲存格內容已被改寫或刪除，找不到相同內容的範圍。")
    if len(candidates) == 1:
        top, left = candidates[0]
        hit, total = _context_score(sheet, anchor, top, left)
        if anchor.get("occurrences", 1) <= 1:
            # 原本唯一：若有表頭／鄰近值可比對，至少要有一項吻合才算證據充分
            ok = total == 0 or hit >= 1
        else:
            # 原本就重複：表頭與鄰近值必須全部吻合
            ok = total > 0 and hit == total
        if ok:
            s = sel_at(top, left)
            return Resolution(STATE_RELOCATED, "", s, cell_excerpt(sheet, s))
        return Resolution(STATE_ORPHANED, "找到內容相同的範圍，但表頭與鄰近值都不吻合，無法確定。")
    scored = sorted(((_context_score(sheet, anchor, t, l)[0], (t, l)) for t, l in candidates), reverse=True)
    if anchor.get("occurrences", 1) > 1:
        # 原本就重複：要求勝出者的表頭與鄰近值全部吻合
        best_hit, best_total = _context_score(sheet, anchor, *scored[0][1])
        if best_hit != best_total:
            return Resolution(STATE_ORPHANED, f"工作表中有 {len(candidates)} 處相同內容的範圍，無法確定是哪一處。")
    if scored[0][0] > scored[1][0] and scored[0][0] >= 1:
        top, left = scored[0][1]
        s = sel_at(top, left)
        return Resolution(STATE_RELOCATED, "", s, cell_excerpt(sheet, s))
    return Resolution(STATE_ORPHANED, f"工作表中有 {len(candidates)} 處相同內容的範圍，無法確定是哪一處。")


# ================================================================ 共用入口

def make_anchor(doc, sel, doc_hash: str) -> tuple[dict, str]:
    if isinstance(doc, FlowDocument):
        if not isinstance(sel, TextSelection):
            raise SelectionError("請先反白一段文字。")
        return make_text_anchor(doc, sel, doc_hash)
    if isinstance(doc, WorkbookDocument):
        if not isinstance(sel, CellSelection):
            raise SelectionError("請先選取儲存格。")
        return make_cell_anchor(doc, sel, doc_hash)
    raise SelectionError("不支援的文件類型。")


def resolve(anchor: dict, doc, doc_hash: str) -> Resolution:
    t = anchor.get("type")
    if t == "text" and isinstance(doc, FlowDocument):
        return resolve_text(anchor, doc, doc_hash)
    if t == "cells" and isinstance(doc, WorkbookDocument):
        return resolve_cells(anchor, doc, doc_hash)
    return Resolution(STATE_ORPHANED, "定位資料與目前文件類型不符。")


# ================================================================ 外部編輯器傳來的選取（Notepad++ 等）

def find_text_near_line(doc: FlowDocument, needle: str, line: int | None) -> TextSelection | None:
    """在文件中找 needle，取最接近 line（1 起算，容許 ±1 的差異）的那一處。

    外部編輯器只傳來「選取文字＋游標行號」，這裡把它轉成本工具的選取範圍。
    找不到、needle 只有空白，或沒有行號又出現多次時回傳 None，交給使用者手動選取。
    """
    # 頭尾的空白與換行（例如整行選取帶到的縮排、行尾）不算，避免把換行也標進註記
    needle = needle.replace("\r\n", "\n").replace("\r", "\n").strip()
    if not needle:
        return None
    hits = _find_all(doc.text, needle)
    if not hits:
        return None
    if line is None:
        return TextSelection(hits[0], hits[0] + len(needle)) if len(hits) == 1 else None

    def distance(h: int) -> tuple[int, int]:
        first = doc.text.count("\n", 0, h) + 1
        last = first + needle.count("\n")
        # 游標可能在選取的開頭或結尾那一行。先以 1 起算比較；同分時再以 0 起算比較
        # （部分 Notepad++ 版本的 $(CURRENT_LINE) 從 0 起算）。
        one_based = min(abs(first - line), abs(last - line))
        zero_based = min(abs(first - (line + 1)), abs(last - (line + 1)))
        return one_based, zero_based

    best = min(hits, key=distance)
    return TextSelection(best, best + len(needle))


# ================================================================ 目前位置的文字描述

def describe_location(doc, sel) -> tuple[str, int | None]:
    """回傳 (顯示用位置, 起始行號)。行號只有純文字／程式檔有；Word 回傳段落、Excel 回傳儲存格範圍。"""
    if isinstance(sel, CellSelection):
        return f"{sel.sheet}!{range_name(sel.r1, sel.c1, sel.r2, sel.c2)}", None
    if isinstance(sel, TextSelection) and isinstance(doc, FlowDocument):
        b1 = doc.block_index_at(sel.start)
        b2 = doc.block_index_at(max(sel.start, sel.end - 1))
        if doc.kind == "text":
            l1, l2 = b1 + 1, b2 + 1
            return (f"第 {l1} 行" if l1 == l2 else f"第 {l1}–{l2} 行"), l1
        return _block_range_label(doc, b1, b2), None
    return "", None


def copy_location_text(path: str, doc, sel) -> str:
    """給「複製位置」用：程式檔為 路徑:行號（多數編輯器可直接跳轉），其他附上位置描述。"""
    label, line = describe_location(doc, sel)
    if line is not None:
        return f"{path}:{line}"
    return f"{path}（{label}）" if label else path
