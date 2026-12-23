"""把文件讀取、註記儲存與定位邏輯接起來；不含任何 Tkinter 程式碼，方便測試。"""
from __future__ import annotations

import os
from dataclasses import dataclass

from . import anchoring
from .anchoring import Resolution, SelectionError
from .readers import LoadedDocument, load_document, DocumentError, NeedEncodingError
from .store import Annotation, AnnotationStore, StoreError, normalize_path, STATUS_OPEN, STATUS_RESOLVED

__all__ = ["AnnotationService", "AnnotationView", "DocumentError", "NeedEncodingError",
           "StoreError", "SelectionError"]


@dataclass
class AnnotationView:
    annotation: Annotation
    resolution: Resolution
    location: str = ""          # 目前位置（例如「第 12 行」）；無法定位時為空
    line: int | None = None     # 目前起始行號（只有純文字／程式檔）
    copy_text: str = ""         # 「複製位置」的內容

    @property
    def original_location(self) -> str:
        return self.annotation.anchor.get("location_hint", "")

    @property
    def location_label(self) -> str:
        """卡片與清單顯示用：目前位置，若與綁定時不同則附上原位置。"""
        orig = self.original_location
        if not self.location:
            return f"原{orig}" if orig else ""
        if orig and orig != self.location:
            return f"目前{self.location}（原{orig}）"
        return f"目前{self.location}"


def make_view(ann: Annotation, loaded: LoadedDocument | None, load_error: str | None) -> AnnotationView:
    if loaded is None:
        return AnnotationView(ann, Resolution(anchoring.STATE_ORPHANED, load_error or "文件未載入。"))
    res = anchoring.resolve(ann.anchor, loaded.doc, loaded.sha256)
    if not res.locatable:
        return AnnotationView(ann, res)
    label, line = anchoring.describe_location(loaded.doc, res.selection)
    return AnnotationView(ann, res, label, line,
                          anchoring.copy_location_text(ann.doc_path or ann.doc_key, loaded.doc, res.selection))


class AnnotationService:
    def __init__(self, store: AnnotationStore):
        self.store = store
        self.loaded: LoadedDocument | None = None
        self.doc_key: str | None = None
        self.doc_path: str | None = None
        self.load_error: str | None = None

    # ------------------------------------------------------------ 文件
    def open(self, path: str, encoding: str | None = None) -> LoadedDocument:
        """開啟文件。失敗時 loaded 為 None，但 doc_key 仍指向此文件，註記清單照樣可看。"""
        key = normalize_path(path)
        self.doc_key, self.doc_path = key, path
        if self.store.writable:
            try:
                self.store.reload()  # 取得其他視窗剛寫入的註記
            except StoreError:
                pass  # store 已進入唯讀保護，畫面會顯示警示
        self.loaded, self.load_error = None, None
        enc = encoding or self.store.get_encoding(key)
        try:
            self.loaded = load_document(path, enc)
        except DocumentError as exc:
            self.load_error = str(exc)
            raise
        if encoding and self.store.writable:
            try:
                self.store.set_encoding(key, encoding)
            except StoreError:
                pass  # 記住編碼只是便利功能，失敗不影響開啟
        return self.loaded

    def reload(self) -> LoadedDocument:
        if not self.doc_path:
            raise DocumentError("尚未開啟文件。")
        return self.open(self.doc_path)

    # ------------------------------------------------------------ 註記
    def views(self) -> list[AnnotationView]:
        if not self.doc_key:
            return []
        return [make_view(ann, self.loaded, self.load_error) for ann in self.store.list(self.doc_key)]

    def view(self, ann_id: str) -> AnnotationView | None:
        for v in self.views():
            if v.annotation.id == ann_id:
                return v
        return None

    def preview(self, selection) -> tuple[dict, str]:
        """建立定位資料與摘錄（尚未儲存）。開浮窗前先呼叫，等於先保存選取範圍。"""
        if self.loaded is None:
            raise SelectionError("請先開啟可讀取的文件。")
        return anchoring.make_anchor(self.loaded.doc, selection, self.loaded.sha256)

    def add(self, anchor: dict, excerpt: str, comment: str, tags: list | None = None) -> Annotation:
        if not comment.strip():
            raise SelectionError("留言不可空白。")
        ann = Annotation.new(self.doc_key, self.doc_path, comment, excerpt, anchor, tags)
        self.store.add(ann)
        return ann

    def edit_comment(self, ann_id: str, comment: str, tags: list | None = None,
                     seen: Annotation | None = None) -> Annotation:
        if not comment.strip():
            raise SelectionError("留言不可空白。")
        return self.store.update_comment(self.doc_key, ann_id, comment, tags, seen)

    # ------------------------------------------------------------ 全部註記（跨文件）
    def all_entries(self, tags=None, mode="all", include_resolved=True) -> list[tuple[Annotation, bool]]:
        """回傳 (註記, 檔案是否存在)。先重讀磁碟，取得其他視窗剛寫入的內容。"""
        if self.store.writable:
            try:
                self.store.reload()
            except StoreError:
                pass
        return [(a, os.path.exists(a.doc_path or a.doc_key))
                for a in self.store.query(tags, mode, include_resolved)]

    def all_views(self, tags=None, mode="all", include_resolved=True) -> list[tuple[AnnotationView, bool]]:
        """跨文件清單：每份文件只讀一次，算出每則註記目前的位置。讀不到的文件不影響其他列。"""
        entries = self.all_entries(tags, mode, include_resolved)
        cache: dict[str, tuple] = {}
        out = []
        for ann, exists in entries:
            path = ann.doc_path or ann.doc_key
            if not exists:
                out.append((make_view(ann, None, "檔案不存在。"), False))
                continue
            if ann.doc_key not in cache:
                try:
                    cache[ann.doc_key] = (load_document(path, self.store.get_encoding(ann.doc_key)), None)
                except DocumentError as exc:
                    cache[ann.doc_key] = (None, str(exc))
            loaded, err = cache[ann.doc_key]
            out.append((make_view(ann, loaded, err), True))
        return out

    def known_tags(self) -> list[str]:
        return self.store.all_tags()

    def set_resolved(self, ann_id: str, resolved: bool) -> Annotation:
        return self.store.set_status(self.doc_key, ann_id, STATUS_RESOLVED if resolved else STATUS_OPEN)

    def rebind(self, ann_id: str, selection) -> Annotation:
        anchor, _ = self.preview(selection)
        return self.store.rebind(self.doc_key, ann_id, anchor)

    def delete(self, ann_id: str) -> None:
        self.store.delete(self.doc_key, ann_id)

    # ------------------------------------------------------------ 待重新定位總覽、跨文件改綁
    def orphan_views(self) -> list[tuple[AnnotationView, bool]]:
        """所有文件中目前找不到位置的未解決註記（含檔案不存在的）。"""
        return [(v, ok) for v, ok in self.all_views(include_resolved=False) if not v.resolution.locatable]

    def load_for(self, ann: Annotation) -> LoadedDocument:
        return load_document(ann.doc_path or ann.doc_key, self.store.get_encoding(ann.doc_key))

    def suggest_for(self, ann: Annotation, loaded: LoadedDocument | None = None):
        from .extras import suggest
        loaded = loaded or self.load_for(ann)
        return suggest(ann.anchor, loaded.doc)

    def rebind_to(self, ann: Annotation, selection, loaded: LoadedDocument | None = None) -> Annotation:
        """把任一文件的註記綁到指定位置（不必是目前開著的文件）。"""
        loaded = loaded or self.load_for(ann)
        anchor, _ = anchoring.make_anchor(loaded.doc, selection, loaded.sha256)
        return self.store.rebind(ann.doc_key, ann.id, anchor)

    def delete_any(self, ann: Annotation) -> None:
        self.store.delete(ann.doc_key, ann.id)
