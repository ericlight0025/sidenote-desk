import os
import zipfile

from tests.helpers import TempDirCase, sha256_file, write_bytes
from doc_annotator.readers import load_document, DocumentError, NeedEncodingError
from samples.fakedocs import build_docx, build_xlsx, DOCX_BODY, XLSX_SHEETS


class TextReaderTests(TempDirCase):
    def test_utf8_bom_and_crlf(self):
        p = self.path("a.txt")
        write_bytes(p, b"\xef\xbb\xbf" + "第一行\r\n第二行".encode("utf-8"))
        doc = load_document(p).doc
        self.assertEqual(doc.text, "第一行\n第二行")
        self.assertEqual(doc.encoding, "utf-8-sig")
        self.assertEqual(doc.blocks[1].label, "第 2 行")

    def test_plain_utf8(self):
        p = self.path("a.sql")
        write_bytes(p, "SELECT '中文' FROM t;".encode("utf-8"))
        self.assertEqual(load_document(p).doc.encoding, "utf-8")

    def test_cp950_requires_user_choice_then_decodes(self):
        p = self.path("big5.txt")
        write_bytes(p, "繁體中文測試".encode("cp950"))
        with self.assertRaises(NeedEncodingError):
            load_document(p)  # 不默默以亂碼顯示
        doc = load_document(p, "cp950").doc
        self.assertEqual(doc.text, "繁體中文測試")

    def test_forced_wrong_encoding_is_error(self):
        p = self.path("bad.txt")
        write_bytes(p, b"\xff\xfe\xfd\x81\x00")
        with self.assertRaises(DocumentError):
            load_document(p, "cp950")

    def test_bom_with_invalid_utf8(self):
        p = self.path("bad-bom.txt")
        write_bytes(p, b"\xef\xbb\xbf\xa4\xa4")
        with self.assertRaises(NeedEncodingError):
            load_document(p)


class DocxReaderTests(TempDirCase):
    def test_runs_and_tables(self):
        p = self.path("a.docx")
        build_docx(p, DOCX_BODY)
        doc = load_document(p).doc
        lines = doc.text.split("\n")
        self.assertIn("本週完成登入頁面的欄位驗證與錯誤提示。", lines)  # 三個 run 接回一段
        self.assertIn("報表匯出 | 王小明 | 進行中", lines)
        self.assertEqual(doc.blocks[1].label, "第 2 段")
        self.assertTrue(doc.blocks[4].label.startswith("表格 1"))

    def test_legacy_and_encrypted_and_corrupt(self):
        p = self.path("old.doc")
        write_bytes(p, b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 100)
        with self.assertRaisesRegex(DocumentError, "舊版"):
            load_document(p)
        p = self.path("locked.docx")  # 加密的 OOXML 實際上是 OLE 容器
        write_bytes(p, b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 100)
        with self.assertRaisesRegex(DocumentError, "加密"):
            load_document(p)
        p = self.path("broken.docx")
        write_bytes(p, b"PK\x03\x04 not really a zip")
        with self.assertRaisesRegex(DocumentError, "損毀"):
            load_document(p)
        p = self.path("empty.docx")
        with zipfile.ZipFile(p, "w") as zf:
            zf.writestr("hello.txt", "x")
        with self.assertRaisesRegex(DocumentError, "word/document.xml"):
            load_document(p)

    def test_unsupported_extension(self):
        p = self.path("x.pdf")
        write_bytes(p, b"%PDF")
        with self.assertRaisesRegex(DocumentError, "不支援"):
            load_document(p)


class XlsxReaderTests(TempDirCase):
    def test_strings_numbers_formulas(self):
        p = self.path("a.xlsx")
        build_xlsx(p, XLSX_SHEETS)
        wb = load_document(p).doc
        self.assertEqual([s.name for s in wb.sheets], ["銷售", "庫存"])
        s = wb.sheet("銷售")
        self.assertEqual(s.cells[(1, 1)].value, "月份")          # shared string
        self.assertEqual(s.cells[(4, 2)].value, "螢幕")          # inline string
        self.assertEqual(s.cells[(2, 3)].value, "10")            # 數字
        self.assertEqual(s.cells[(2, 5)].formula, "C2*D2")       # 公式本身
        self.assertEqual(s.cells[(2, 5)].value, "5000")          # 檔內快取值，不重新計算
        self.assertEqual(s.cells[(5, 5)].formula, "SUM(E2:E4)")

    def test_legacy_xls(self):
        p = self.path("old.xls")
        write_bytes(p, b"\xd0\xcf\x11\xe0" + b"\x00" * 10)
        with self.assertRaisesRegex(DocumentError, "舊版"):
            load_document(p)

    def test_reading_does_not_modify_file(self):
        p = self.path("a.xlsx")
        build_xlsx(p, XLSX_SHEETS)
        before, mtime = sha256_file(p), os.path.getmtime(p)
        load_document(p)
        self.assertEqual(sha256_file(p), before)
        self.assertEqual(os.path.getmtime(p), mtime)
