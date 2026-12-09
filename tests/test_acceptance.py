"""規格第六節驗收項目（不含 GUI）：建立、重開、改版重定位、待重新定位、手動重新綁定。"""
import os

from tests.helpers import TempDirCase, sha256_file, write_bytes
from doc_annotator.anchoring import TextSelection, CellSelection, STATE_OK, STATE_RELOCATED, STATE_ORPHANED
from doc_annotator.store import STATUS_RESOLVED
from samples.fakedocs import (build_docx, build_xlsx, DOCX_BODY, XLSX_SHEETS,
                              JAVA_SOURCE, SQL_SOURCE, TXT_SOURCE)


def text_sel(svc, needle, nth=0):
    text = svc.loaded.doc.text
    i = -1
    for _ in range(nth + 1):
        i = text.index(needle, i + 1)
    return TextSelection(i, i + len(needle))


class Base(TempDirCase):
    def annotate(self, path, sel_fn, comment="測試留言"):
        svc = self.new_service()
        svc.open(path)
        sel = sel_fn(svc)
        anchor, excerpt = svc.preview(sel)
        ann = svc.add(anchor, excerpt, comment)
        return ann, excerpt

    def reopen_view(self, path, ann_id, encoding=None):
        svc = self.new_service()  # 關閉重開：新 store 從磁碟讀
        svc.open(path, encoding)
        return svc, svc.view(ann_id)


class FiveFormatsRoundTrip(Base):
    """1. 五種格式：選取 → 新增 → 關閉重開後仍在；原檔 SHA-256 前後一樣。"""

    def _roundtrip(self, path, sel_fn, expect_excerpt):
        before = sha256_file(path)
        ann, excerpt = self.annotate(path, sel_fn)
        self.assertIn(expect_excerpt, excerpt)
        svc, v = self.reopen_view(path, ann.id)
        self.assertIsNotNone(v)
        self.assertEqual(v.annotation.comment, "測試留言")
        self.assertEqual(v.resolution.state, STATE_OK)
        self.assertEqual(sha256_file(path), before)

    def test_txt(self):
        p = self.path("note.txt"); write_bytes(p, b"\xef\xbb\xbf" + TXT_SOURCE.encode("utf-8"))
        self._roundtrip(p, lambda s: text_sel(s, "登入頁面驗收"), "登入頁面驗收")

    def test_java(self):
        p = self.path("A.java"); write_bytes(p, JAVA_SOURCE.encode("utf-8"))
        self._roundtrip(p, lambda s: text_sel(s, "subtotal * (1 + TAX_RATE)"), "TAX_RATE")

    def test_sql(self):
        p = self.path("q.sql"); write_bytes(p, SQL_SOURCE.encode("utf-8"))
        self._roundtrip(p, lambda s: text_sel(s, "o.status = 'PAID'"), "PAID")

    def test_docx_cross_paragraph(self):
        p = self.path("w.docx"); build_docx(p, DOCX_BODY)
        self._roundtrip(p, lambda s: text_sel(s, "錯誤提示。\n下週預計"), "錯誤提示。\n下週預計")

    def test_xlsx_rect(self):
        p = self.path("x.xlsx"); build_xlsx(p, XLSX_SHEETS)
        self._roundtrip(p, lambda s: CellSelection("銷售", 2, 3, 3, 4), "銷售!C2:D3")

    def test_cp950_text(self):
        p = self.path("big5.txt"); write_bytes(p, TXT_SOURCE.encode("cp950"))
        before = sha256_file(p)
        svc = self.new_service()
        svc.open(p, "cp950")
        sel = text_sel(svc, "報表匯出")
        a, ex = svc.preview(sel)
        ann = svc.add(a, ex, "big5")
        svc2 = self.new_service()
        svc2.open(p)  # 記得上次選的 CP950
        self.assertEqual(svc2.view(ann.id).resolution.state, STATE_OK)
        self.assertEqual(sha256_file(p), before)


class RelocateAfterEdit(Base):
    """2. 上方插行／插段落／插列後，能找到正確的新位置。"""

    def _check_text(self, name, content, needle, inserted):
        p = self.path(name); write_bytes(p, content.encode("utf-8"))
        ann, _ = self.annotate(p, lambda s: text_sel(s, needle))
        write_bytes(p, (inserted + content).encode("utf-8"))
        svc, v = self.reopen_view(p, ann.id)
        self.assertEqual(v.resolution.state, STATE_RELOCATED)
        s = v.resolution.selection
        self.assertEqual(svc.loaded.doc.text[s.start:s.end], needle)
        self.assertEqual(s.start, svc.loaded.doc.text.index(needle))

    def test_txt_insert_lines_above(self):
        self._check_text("n.txt", TXT_SOURCE, "報表匯出延到下個版本", "新增一行\n又一行\n")

    def test_java_insert_lines_above(self):
        self._check_text("A.java", JAVA_SOURCE, "return subtotal", "// header\nimport java.util.*;\n\n")

    def test_sql_insert_lines_above(self):
        self._check_text("q.sql", SQL_SOURCE, "ORDER BY o.amount DESC", "-- 新增說明\n-- 第二行\n")

    def test_duplicate_snippet_relocated_by_context(self):
        content = "a = 1;\nprint(total);\nb = 2;\nprint(total);\nc = 3;\n"
        p = self.path("dup.java"); write_bytes(p, content.encode())
        ann, _ = self.annotate(p, lambda s: text_sel(s, "print(total);", nth=1))
        write_bytes(p, ("// new\n" + content).encode())
        svc, v = self.reopen_view(p, ann.id)
        self.assertEqual(v.resolution.state, STATE_RELOCATED)
        text = svc.loaded.doc.text
        self.assertEqual(v.resolution.selection.start, text.index("print(total);", text.index("b = 2")))

    def test_docx_insert_paragraph_above(self):
        p = self.path("w.docx"); build_docx(p, DOCX_BODY)
        ann, _ = self.annotate(p, lambda s: text_sel(s, "測試環境資料不足"))
        build_docx(p, ["新插入的第一段", "新插入的第二段"] + DOCX_BODY)
        svc, v = self.reopen_view(p, ann.id)
        self.assertEqual(v.resolution.state, STATE_RELOCATED)
        s = v.resolution.selection
        self.assertEqual(svc.loaded.doc.text[s.start:s.end], "測試環境資料不足")

    def test_docx_paragraph_moved(self):
        p = self.path("w.docx"); build_docx(p, DOCX_BODY)
        ann, _ = self.annotate(p, lambda s: text_sel(s, "報表匯出與權限設定"))
        body = list(DOCX_BODY)
        moved = body.pop(2)
        body.append(moved)  # 原段落移到最後
        build_docx(p, body)
        svc, v = self.reopen_view(p, ann.id)
        self.assertEqual(v.resolution.state, STATE_RELOCATED)
        s = v.resolution.selection
        self.assertEqual(svc.loaded.doc.text[s.start:s.end], "報表匯出與權限設定")

    def test_xlsx_insert_rows_above_rect(self):
        p = self.path("x.xlsx"); build_xlsx(p, XLSX_SHEETS)
        ann, _ = self.annotate(p, lambda s: CellSelection("銷售", 3, 2, 4, 3))  # B3:C4 矩形
        name, rows = XLSX_SHEETS[0]
        build_xlsx(p, [(name, [["報表標題"], []] + rows), XLSX_SHEETS[1]])  # 上方插兩列
        svc, v = self.reopen_view(p, ann.id)
        self.assertEqual(v.resolution.state, STATE_RELOCATED)
        self.assertEqual(v.resolution.selection, CellSelection("銷售", 5, 2, 6, 3))

    def test_xlsx_other_sheet_insert_row(self):
        p = self.path("x.xlsx"); build_xlsx(p, XLSX_SHEETS)
        ann, ex = self.annotate(p, lambda s: CellSelection("庫存", 3, 3, 3, 3))  # 滑鼠 80（第二張表）
        self.assertTrue(ex.startswith("庫存!C3"))
        name, rows = XLSX_SHEETS[1]
        build_xlsx(p, [XLSX_SHEETS[0], (name, [rows[0], ["耳機", "台南", 80]] + rows[1:])])
        # 插入的新列也是 80：內容相同，要靠列鍵（A 欄品項）分辨
        svc, v = self.reopen_view(p, ann.id)
        self.assertEqual(v.resolution.state, STATE_RELOCATED)
        self.assertEqual(v.resolution.selection, CellSelection("庫存", 4, 3, 4, 3))

    def test_xlsx_formula_cell_after_insert(self):
        p = self.path("x.xlsx"); build_xlsx(p, XLSX_SHEETS)
        ann, ex = self.annotate(p, lambda s: CellSelection("銷售", 5, 5, 5, 5))
        self.assertIn("SUM(E2:E4)", ex)
        name, rows = XLSX_SHEETS[0]
        new_rows = [rows[0], ["零月", "線材", 1, 100, ("f", "C2*D2", 100)]] + [
            r[:4] + [("f", f"C{i + 3}*D{i + 3}", r[4][2])] for i, r in enumerate(rows[1:4])
        ] + [[None, "合計", ("f", "SUM(C2:C5)", 40), None, ("f", "SUM(E2:E5)", 29400)]]
        build_xlsx(p, [(name, new_rows), XLSX_SHEETS[1]])
        svc, v = self.reopen_view(p, ann.id)
        # 合計金額已改變（29300 → 29400）：內容不同，不可只憑座標或表頭硬貼
        self.assertEqual(v.resolution.state, STATE_ORPHANED)


class OrphanedCases(Base):
    """3. 改寫、刪除、重複無法區分：舊留言與原摘錄仍在，不高亮，可手動重新綁定。"""

    def _assert_orphan_then_rebind(self, path, ann_id, excerpt, new_sel_fn):
        svc, v = self.reopen_view(path, ann_id)
        self.assertEqual(v.resolution.state, STATE_ORPHANED)
        self.assertIsNone(v.resolution.selection)        # 不做錯誤高亮
        self.assertFalse(v.resolution.locatable)
        self.assertEqual(v.annotation.original_excerpt, excerpt)
        self.assertEqual(v.annotation.comment, "測試留言")
        svc.rebind(ann_id, new_sel_fn(svc))
        svc2, v2 = self.reopen_view(path, ann_id)
        self.assertEqual(v2.resolution.state, STATE_OK)
        self.assertEqual(v2.annotation.id, ann_id)
        self.assertEqual(v2.annotation.original_excerpt, excerpt)  # 最初摘錄保留
        return svc2, v2

    def test_text_rewritten(self):
        p = self.path("n.txt"); write_bytes(p, TXT_SOURCE.encode())
        ann, ex = self.annotate(p, lambda s: text_sel(s, "報表匯出延到下個版本"))
        write_bytes(p, TXT_SOURCE.replace("報表匯出延到下個版本", "報表匯出改為本版完成").encode())
        svc, v = self._assert_orphan_then_rebind(p, ann.id, ex, lambda s: text_sel(s, "報表匯出改為本版完成"))
        s = v.resolution.selection
        self.assertEqual(svc.loaded.doc.text[s.start:s.end], "報表匯出改為本版完成")

    def test_text_deleted(self):
        p = self.path("A.java"); write_bytes(p, JAVA_SOURCE.encode())
        ann, ex = self.annotate(p, lambda s: text_sel(s, "double subtotal = price * qty;"))
        write_bytes(p, JAVA_SOURCE.replace("        double subtotal = price * qty;\n", "").encode())
        self._assert_orphan_then_rebind(p, ann.id, ex, lambda s: text_sel(s, "return subtotal"))

    def test_duplicates_indistinguishable(self):
        p = self.path("q.sql"); write_bytes(p, b"SELECT 1;\nSELECT 2;\n")
        ann, ex = self.annotate(p, lambda s: text_sel(s, "SELECT 2;"))
        write_bytes(p, b"SELECT 2;\nSELECT 2;\nSELECT 2;\n")
        self._assert_orphan_then_rebind(p, ann.id, ex, lambda s: text_sel(s, "SELECT 2;", nth=1))

    def test_original_duplicate_one_removed_not_guessed(self):
        content = "x\nTODO\ny\nTODO\nz\n"
        p = self.path("t.txt"); write_bytes(p, content.encode())
        ann, ex = self.annotate(p, lambda s: text_sel(s, "TODO", nth=1))
        write_bytes(p, "x\nTODO\nrewritten\n".encode())  # 被註記的那一個不見了
        svc, v = self.reopen_view(p, ann.id)
        self.assertEqual(v.resolution.state, STATE_ORPHANED)

    def test_docx_paragraph_rewritten(self):
        p = self.path("w.docx"); build_docx(p, DOCX_BODY)
        ann, ex = self.annotate(p, lambda s: text_sel(s, "測試環境資料不足"))
        build_docx(p, [x if not (isinstance(x, str) and x.startswith("風險")) else "風險：已補齊資料。"
                       for x in DOCX_BODY])
        self._assert_orphan_then_rebind(p, ann.id, ex, lambda s: text_sel(s, "已補齊資料"))

    def test_xlsx_cell_rewritten(self):
        p = self.path("x.xlsx"); build_xlsx(p, XLSX_SHEETS)
        ann, ex = self.annotate(p, lambda s: CellSelection("庫存", 4, 3, 4, 3))  # 15
        name, rows = XLSX_SHEETS[1]
        build_xlsx(p, [XLSX_SHEETS[0], (name, rows[:3] + [["螢幕", "高雄", 99]])])
        self._assert_orphan_then_rebind(p, ann.id, ex, lambda s: CellSelection("庫存", 4, 3, 4, 3))

    def test_xlsx_sheet_missing(self):
        p = self.path("x.xlsx"); build_xlsx(p, XLSX_SHEETS)
        ann, ex = self.annotate(p, lambda s: CellSelection("庫存", 2, 1, 2, 3))
        build_xlsx(p, [XLSX_SHEETS[0]])
        svc, v = self.reopen_view(p, ann.id)
        self.assertEqual(v.resolution.state, STATE_ORPHANED)
        self.assertIn("工作表", v.resolution.reason)
        self.assertEqual(v.annotation.original_excerpt, ex)

    def test_xlsx_duplicate_rows_indistinguishable(self):
        p = self.path("x.xlsx")
        build_xlsx(p, [("表", [["名稱", "值"], ["A", 1], ["B", 2]])])
        ann, ex = self.annotate(p, lambda s: CellSelection("表", 3, 1, 3, 2))  # B,2
        build_xlsx(p, [("表", [["名稱", "值"], ["A", 1], ["B", 2], ["A", 1], ["B", 2]])])  # 兩處連前後文都相同
        svc, v = self.reopen_view(p, ann.id)
        self.assertEqual(v.resolution.state, STATE_ORPHANED)

    def test_resolved_annotation_visible_after_change(self):
        p = self.path("n.txt"); write_bytes(p, TXT_SOURCE.encode())
        ann, ex = self.annotate(p, lambda s: text_sel(s, "決議一"))
        svc = self.new_service(); svc.open(p); svc.set_resolved(ann.id, True)
        write_bytes(p, "全部重寫\n".encode())
        svc, v = self.reopen_view(p, ann.id)
        self.assertEqual(v.annotation.status, STATUS_RESOLVED)
        self.assertEqual(v.resolution.state, STATE_ORPHANED)
        self.assertEqual(v.annotation.original_excerpt, ex)

    def test_edit_comment_does_not_change_binding(self):
        p = self.path("n.txt"); write_bytes(p, TXT_SOURCE.encode())
        ann, _ = self.annotate(p, lambda s: text_sel(s, "決議二"))
        svc = self.new_service(); svc.open(p)
        before = svc.view(ann.id).annotation.anchor
        svc.edit_comment(ann.id, "新的留言")
        svc, v = self.reopen_view(p, ann.id)
        self.assertEqual(v.annotation.anchor, before)
        self.assertEqual(v.annotation.comment, "新的留言")

    def test_unreadable_document_keeps_annotations(self):
        p = self.path("w.docx"); build_docx(p, DOCX_BODY)
        ann, ex = self.annotate(p, lambda s: text_sel(s, "週報"))
        write_bytes(p, b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 64)  # 被加密
        svc = self.new_service()
        with self.assertRaises(Exception):
            svc.open(p)
        views = svc.views()
        self.assertEqual(len(views), 1)
        self.assertEqual(views[0].annotation.original_excerpt, ex)
        self.assertFalse(views[0].resolution.locatable)

    def test_whitespace_selection_rejected(self):
        p = self.path("n.txt"); write_bytes(p, b"a\n\n\nb")
        svc = self.new_service(); svc.open(p)
        from doc_annotator.anchoring import SelectionError
        with self.assertRaises(SelectionError):
            svc.preview(TextSelection(1, 3))

    def test_path_identity_normalized(self):
        p = self.path("n.txt"); write_bytes(p, TXT_SOURCE.encode())
        ann, _ = self.annotate(p, lambda s: text_sel(s, "決議二"))
        odd = os.path.join(self.docs, ".", "..", "docs", "n.txt")
        svc, v = self.reopen_view(odd, ann.id)
        self.assertIsNotNone(v)
