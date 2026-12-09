"""目前位置（行號／段落／儲存格）與「複製位置」。"""
import os

from tests.helpers import TempDirCase, write_bytes
from doc_annotator.anchoring import TextSelection, CellSelection
from samples.fakedocs import build_docx, build_xlsx, DOCX_BODY, XLSX_SHEETS, SQL_SOURCE


class LocationTests(TempDirCase):
    def add(self, path, sel_fn, tags=None):
        svc = self.new_service(); svc.open(path)
        a, ex = svc.preview(sel_fn(svc))
        return svc.add(a, ex, "c", tags or ["t"]).id

    def test_current_line_after_insert(self):
        p = self.path("q.sql"); write_bytes(p, SQL_SOURCE.encode())
        def sel(svc):
            i = svc.loaded.doc.text.index("ORDER BY"); return TextSelection(i, i + 8)
        ann_id = self.add(p, sel)
        svc = self.new_service(); svc.open(p)
        v = svc.view(ann_id)
        self.assertEqual((v.location, v.line, v.location_label), ("第 6 行", 6, "目前第 6 行"))
        self.assertEqual(v.copy_text, f"{p}:6")
        write_bytes(p, ("-- a\n-- b\n-- c\n" + SQL_SOURCE).encode())
        svc = self.new_service(); svc.open(p)
        v = svc.view(ann_id)
        self.assertEqual(v.line, 9)
        self.assertEqual(v.location_label, "目前第 9 行（原第 6 行）")
        self.assertEqual(v.copy_text, f"{p}:9")

    def test_multiline_range(self):
        p = self.path("q.sql"); write_bytes(p, SQL_SOURCE.encode())
        def sel(svc):
            t = svc.loaded.doc.text; i = t.index("FROM"); j = t.index("'2026-12-01'") + 12
            return TextSelection(i, j)
        ann_id = self.add(p, sel)
        svc = self.new_service(); svc.open(p)
        self.assertEqual(svc.view(ann_id).location, "第 3–4 行")

    def test_orphan_has_no_current_location(self):
        p = self.path("q.sql"); write_bytes(p, SQL_SOURCE.encode())
        def sel(svc):
            i = svc.loaded.doc.text.index("ORDER BY"); return TextSelection(i, i + 8)
        ann_id = self.add(p, sel)
        write_bytes(p, b"SELECT 1;\n")
        svc = self.new_service(); svc.open(p)
        v = svc.view(ann_id)
        self.assertEqual(v.location, "")
        self.assertEqual(v.location_label, "原第 6 行")
        self.assertEqual(v.copy_text, "")

    def test_all_views_across_formats(self):
        sql = self.path("q.sql"); write_bytes(sql, SQL_SOURCE.encode())
        docx = self.path("w.docx"); build_docx(docx, DOCX_BODY)
        xlsx = self.path("x.xlsx"); build_xlsx(xlsx, XLSX_SHEETS)
        gone = self.path("gone.sql"); write_bytes(gone, SQL_SOURCE.encode())
        def text_sel(needle):
            def f(svc):
                i = svc.loaded.doc.text.index(needle); return TextSelection(i, i + len(needle))
            return f
        self.add(sql, text_sel("ORDER BY"), ["財務"])
        self.add(docx, text_sel("測試環境"), ["財務"])
        self.add(xlsx, lambda s: CellSelection("庫存", 2, 2, 3, 3), ["財務"])
        self.add(gone, text_sel("FROM"), ["財務"])
        os.remove(gone)
        build_xlsx(xlsx, [XLSX_SHEETS[0], ("庫存", [["新表頭說明"]] + XLSX_SHEETS[1][1])])  # 庫存插一列
        svc = self.new_service()
        locs = {os.path.basename(v.annotation.doc_path): (v.location_label, exists)
                for v, exists in svc.all_views(["財務"])}
        self.assertEqual(locs["q.sql"], ("目前第 6 行", True))
        self.assertEqual(locs["w.docx"], ("目前第 4 段", True))
        self.assertEqual(locs["x.xlsx"], ("目前庫存!B3:C4（原庫存!B2:C3）", True))
        self.assertEqual(locs["gone.sql"], ("原第 3 行", False))
