"""進階功能的純邏輯（不含 Tkinter）：類別、模糊搜尋、匯出、待重新定位的建議位置。"""
from __future__ import annotations

import csv
import html
import os
from dataclasses import dataclass
from difflib import SequenceMatcher

from .anchoring import (TextSelection, CellSelection, find_range_candidates, _context_score,
                        _find_all, _common_prefix_len, _common_suffix_len, describe_location)
from .readers import FlowDocument, WorkbookDocument, range_name

# ================================================================ 類別（檔案類型）

CATEGORIES = ["Word", "Excel", "Java", "TXT", "SQL"]
_EXT_CATEGORY = {".docx": "Word", ".xlsx": "Excel", ".java": "Java", ".txt": "TXT", ".sql": "SQL"}


def category_of(path: str) -> str:
    return _EXT_CATEGORY.get(os.path.splitext(path)[1].lower(), "其他")


# ================================================================ 模糊搜尋

def _approx_distance(term: str, text: str) -> int:
    """term 與 text 中「任一段」的最小編輯距離（Sellers 演算法：起點不限）。"""
    m = len(term)
    prev = list(range(m + 1))
    best = m
    for ch in text:
        cur = [0]
        for i in range(1, m + 1):
            cost = 0 if term[i - 1] == ch else 1
            cur.append(min(prev[i] + 1, cur[i - 1] + 1, prev[i - 1] + cost))
        if cur[m] < best:
            best = cur[m]
            if best == 0:
                return 0
        prev = cur
    return best


def _term_score(term: str, hay: str) -> float:
    """單一關鍵字在 hay 中的相符度 0～1。
    完全包含＝1。3 個字以上容許約每 3 個字錯 1 個（錯字、少字、多字）；1～2 個字必須完全相同，
    否則像「確認」只要出現「確」就算符合，結果會太雜。"""
    if term in hay:
        return 1.0
    m = len(term)
    if m < 3:
        return 0.0
    k = max(1, m // 3)
    # 只在關鍵字的兩字組出現的地方附近做編輯距離比對，10,000 則也很快
    windows = set()
    for i in range(m - 1):
        p = hay.find(term[i:i + 2])
        if p != -1:
            windows.add(max(0, p - i - k))
    if not windows:
        return 0.0
    best = k + 1
    for start in windows:
        d = _approx_distance(term, hay[start:start + m + 2 * k])
        best = min(best, d)
        if best == 0:
            break
    if best > k:
        return 0.0
    return round(1.0 - best / m, 2)


def search_haystack(ann, view=None) -> str:
    parts = [ann.comment, ann.original_excerpt, " ".join(ann.tags), os.path.basename(ann.doc_path or ann.doc_key)]
    if view is not None and getattr(view.resolution, "current_excerpt", ""):
        parts.append(view.resolution.current_excerpt)
    return "\n".join(parts).casefold()


def fuzzy_score(query: str, hay: str) -> float:
    """以空白分隔的每個關鍵字都要找得到（可容許錯字）；回傳 0～1，0 表示不符合。空查詢回傳 1。"""
    terms = query.casefold().split()
    if not terms:
        return 1.0
    scores = []
    for t in terms:
        s = _term_score(t, hay)
        if s <= 0:
            return 0.0
        scores.append(s)
    return sum(scores) / len(scores)


def filter_rows(rows, query: str = "", categories=None, haystack=None):
    """rows：可疊代的 (ann, …) tuple。回傳 [(score, row)]，依相符度高到低（同分保持原順序）。"""
    cats = set(categories) if categories else None
    out = []
    for row in rows:
        ann = row[0].annotation if hasattr(row[0], "annotation") else row[0]
        if cats is not None and category_of(ann.doc_path or ann.doc_key) not in cats:
            continue
        hay = haystack(row) if haystack else search_haystack(ann)
        sc = fuzzy_score(query, hay)
        if sc > 0:
            out.append((sc, row))
    if query.strip():
        out.sort(key=lambda x: -x[0])
    return out


# ================================================================ 匯出

EXPORT_FIELDS = ["檔名", "類別", "目前位置", "留言", "標籤", "處理狀態", "定位狀態", "建立時間", "原文摘錄", "完整路徑"]


def export_records(views, include_excerpt=True, include_path=True) -> tuple[list[str], list[list[str]]]:
    fields = [f for f in EXPORT_FIELDS
              if (include_excerpt or f != "原文摘錄") and (include_path or f != "完整路徑")]
    rows = []
    for v in views:
        a = v.annotation
        path = a.doc_path or a.doc_key
        rec = {
            "檔名": os.path.basename(path), "類別": category_of(path),
            "目前位置": v.location_label or "（找不到）", "留言": a.comment, "標籤": "、".join(a.tags),
            "處理狀態": "已解決" if a.status == "resolved" else "未解決", "定位狀態": v.resolution.label,
            "建立時間": a.created_at.replace("T", " ")[:16], "原文摘錄": a.original_excerpt, "完整路徑": path,
        }
        rows.append([_csv_safe(rec[f]) for f in fields])
    return fields, rows


def _csv_safe(s: str) -> str:
    """防 CSV 公式注入：以 = + - @ 開頭的內容在 Excel 會被當成公式，前面加單引號。"""
    s = str(s)
    return "'" + s if s[:1] in ("=", "+", "-", "@", "\t", "\r") else s


def export_csv(path: str, views, include_excerpt=True, include_path=True) -> int:
    fields, rows = export_records(views, include_excerpt, include_path)
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:  # 有 BOM，Excel 直接開不會亂碼
        w = csv.writer(fh)
        w.writerow(fields)
        w.writerows(rows)
    return len(rows)


def export_html(path: str, views, include_excerpt=True, include_path=True, title="註記報告") -> int:
    fields, rows = export_records(views, include_excerpt, include_path)
    rows = [[c[1:] if c.startswith("'") and c[1:2] in ("=", "+", "-", "@") else c for c in r] for r in rows]
    from datetime import datetime
    e = html.escape
    head = "".join(f"<th>{e(f)}</th>" for f in fields)
    body = "\n".join("<tr>" + "".join(f"<td>{e(c)}</td>" for c in r) + "</tr>" for r in rows)
    doc = f"""<!DOCTYPE html>
<html lang="zh-Hant"><head><meta charset="utf-8"><title>{e(title)}</title>
<style>
body{{font-family:-apple-system,"Microsoft JhengHei","PingFang TC",sans-serif;background:#f2f2f7;color:#000;margin:24px}}
h1{{font-size:28px;margin:0 0 4px}} .sub{{color:#8e8e93;margin-bottom:16px}}
table{{border-collapse:separate;border-spacing:0;background:#fff;border-radius:12px;overflow:hidden;width:100%}}
th{{text-align:left;background:#f9f9fb;color:#6e6e73;font-weight:600;font-size:13px}}
th,td{{padding:10px 12px;border-bottom:1px solid #e5e5ea;vertical-align:top;font-size:14px;white-space:pre-wrap}}
tr:last-child td{{border-bottom:none}}
</style></head><body>
<h1>{e(title)}</h1><div class="sub">共 {len(rows)} 則 · 產生於 {datetime.now():%Y-%m-%d %H:%M}</div>
<table><thead><tr>{head}</tr></thead><tbody>
{body}
</tbody></table></body></html>
"""
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(doc)
    return len(rows)


# ================================================================ 待重新定位：建議位置

@dataclass
class Suggestion:
    selection: TextSelection | CellSelection
    score: float          # 0～1
    label: str            # 例如「第 12 行」
    excerpt: str          # 建議位置目前的內容


def suggest(anchor: dict, doc) -> Suggestion | None:
    """找最可能的位置，給使用者確認後再綁定（不會自動綁）。找不到合理候選時回傳 None。"""
    if anchor.get("type") == "text" and isinstance(doc, FlowDocument):
        return _suggest_text(anchor, doc)
    if anchor.get("type") == "cells" and isinstance(doc, WorkbookDocument):
        return _suggest_cells(anchor, doc)
    return None


def _make(doc, sel, score, excerpt):
    label, _ = describe_location(doc, sel)
    return Suggestion(sel, round(score, 2), label, excerpt)


def _suggest_text(anchor: dict, doc: FlowDocument) -> Suggestion | None:
    exact, prefix, suffix = anchor["exact"], anchor.get("prefix", ""), anchor.get("suffix", "")
    text = doc.text
    hits = _find_all(text, exact)
    if hits:
        # 原文還在（重複出現）：前後文最像的那處
        full = max(1, len(prefix) + len(suffix))
        best = max(hits, key=lambda h: (_common_suffix_len(text[max(0, h - len(prefix)):h], prefix)
                                        + _common_prefix_len(text[h + len(exact):h + len(exact) + len(suffix)], suffix),
                                        -abs(h - anchor.get("start", 0))))
        ctx = (_common_suffix_len(text[max(0, best - len(prefix)):best], prefix)
               + _common_prefix_len(text[best + len(exact):best + len(exact) + len(suffix)], suffix))
        return _make(doc, TextSelection(best, best + len(exact)), 0.6 + 0.4 * ctx / full, exact)
    # 原文被改寫，但前後文還在：取前文結尾與後文開頭之間的那段
    ctx = _between_context(text, exact, prefix, suffix, anchor.get("start", 0))
    if ctx is not None:
        return _make(doc, ctx[0], ctx[1], text[ctx[0].start:ctx[0].end])
    # 前後文也變了：逐行／段比對，找最像的一段（先用 quick_ratio 篩掉明顯不像的）
    target = exact.strip()
    if not target:
        return None
    hint = anchor.get("block_hint", 0)
    best = (0.0, None)
    sm = SequenceMatcher(None, autojunk=False)
    sm.set_seq2(target)
    nb = len(doc.blocks)
    span = max(1, len(target.splitlines()))
    for i, b in enumerate(doc.blocks):
        j = min(nb - 1, i + span - 1)
        seg = text[b.start:doc.blocks[j].end]
        if not seg.strip():
            continue
        sm.set_seq1(seg.strip())
        if sm.real_quick_ratio() <= best[0] or sm.quick_ratio() <= best[0]:
            continue
        r = sm.ratio() - 0.0001 * min(abs(i - hint), 1000) / 1000  # 同分時偏好靠近原位置
        if r > best[0]:
            best = (r, (b.start, doc.blocks[j].end))
    if best[1] is None or best[0] < 0.45:
        return None
    s, e = best[1]
    seg = text[s:e]
    lead = len(seg) - len(seg.lstrip())
    trail = len(seg) - len(seg.rstrip())
    sel = TextSelection(s + lead, e - trail)
    return _make(doc, sel, best[0], text[sel.start:sel.end])


def _between_context(text: str, exact: str, prefix: str, suffix: str, orig_start: int):
    tail = prefix[-20:].lstrip() if prefix.strip() else ""
    head = suffix[:20].rstrip() if suffix.strip() else ""
    if not tail and not head:
        return None
    limit = len(exact) * 3 + 40
    best = None
    tails = _find_all(text, tail)[:500] if tail else []
    heads = _find_all(text, head)[:500] if head else []
    pairs = []
    if tails and heads:
        import bisect
        for t in tails:
            s0 = t + len(tail)
            k = bisect.bisect_left(heads, s0)
            if k < len(heads) and heads[k] - s0 <= limit:
                pairs.append((s0, heads[k]))
    elif tails and not head:
        pairs = [(t + len(tail), min(len(text), t + len(tail) + len(exact))) for t in tails]
    elif heads and not tail:
        pairs = [(max(0, h - len(exact)), h) for h in heads]
    for s0, e0 in pairs:
        seg = text[s0:e0]
        lead = len(seg) - len(seg.lstrip())
        trail = len(seg) - len(seg.rstrip())
        s1, e1 = s0 + lead, e0 - trail
        if e1 <= s1:
            continue
        r = SequenceMatcher(None, exact.strip(), text[s1:e1], autojunk=False).ratio()
        both = 1.0 if (tail and head) else 0.8
        score = (0.5 + 0.5 * r) * both
        key = (score, -abs(s1 - orig_start))
        if best is None or key > best[0]:
            best = (key, TextSelection(s1, e1), score)
    if best is None or best[2] < 0.5:
        return None
    return best[1], best[2]


def _suggest_cells(anchor: dict, doc: WorkbookDocument) -> Suggestion | None:
    sheet = doc.sheet(anchor["sheet"]) or (doc.sheets[0] if doc.sheets else None)
    if sheet is None:
        return None
    rows, cols = anchor["rows"], anchor["cols"]
    keys = anchor["keys"]

    def sel_at(r, c):
        return CellSelection(sheet.name, r, c, r + rows - 1, c + cols - 1)

    def excerpt(sel):
        return " | ".join(sheet.key(r, c) for r in range(sel.r1, sel.r2 + 1) for c in range(sel.c1, sel.c2 + 1))[:200]

    cands = find_range_candidates(sheet, keys) if any(k for row in keys for k in row) else []
    if cands:
        top, left = max(cands, key=lambda tl: (_context_score(sheet, anchor, *tl)[0],
                                               -abs(tl[0] - anchor["r1"]) - abs(tl[1] - anchor["c1"])))
        hit, total = _context_score(sheet, anchor, top, left)
        s = sel_at(top, left)
        return _make(doc, s, 0.6 + 0.4 * (hit / total if total else 0.5), excerpt(s))
    # 內容被改寫：只比對左上角那格，找最像的值
    want = keys[0][0] if keys and keys[0] else ""
    if not want:
        return None
    best = (0.0, None)
    sm = SequenceMatcher(None, autojunk=False)
    sm.set_seq2(want)
    for (r, c), cell in sheet.cells.items():
        sm.set_seq1(cell.key)
        if sm.real_quick_ratio() <= best[0] or sm.quick_ratio() <= best[0]:
            continue
        rt = sm.ratio()
        if rt > best[0]:
            best = (rt, (r, c))
    if best[1] is None or best[0] < 0.5:
        return None
    s = sel_at(*best[1])
    return _make(doc, s, best[0] * 0.9, excerpt(s))


__all__ = ["CATEGORIES", "category_of", "fuzzy_score", "filter_rows", "search_haystack", "export_csv",
           "export_html", "export_records", "Suggestion", "suggest", "range_name"]
