"""弱點測試：惡意或異常的文件、信箱請求。全部應「清楚拒絕」或安全略過，不可當掉、不可讀到外部檔案。"""
import json
import os
import struct
import zipfile
from unittest import mock

from tests.helpers import TempDirCase, write_bytes
from doc_annotator import readers, instance
from doc_annotator.readers import load_document, DocumentError

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
LOL = '<!ENTITY a0 "lol">' + "".join(f'<!ENTITY a{i} "{("&a%d;" % (i - 1)) * 10}">' for i in range(1, 10))


def body(inner: str) -> str:
    return f'<w:document xmlns:w="{W}"><w:body><w:p><w:r><w:t>{inner}</w:t></w:r></w:p></w:body></w:document>'


class SecurityTests(TempDirCase):
    def docx(self, name, xml):
        p = self.path(name)
        with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("word/document.xml", xml)
        return p

    def xlsx(self, name, sheet_xml, target="worksheets/sheet1.xml"):
        p = self.path(name)
        with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("xl/workbook.xml", f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>'
                                          f'<sheet name="s" sheetId="1" r:id="rId1"/></sheets></workbook>')
            z.writestr("xl/_rels/workbook.xml.rels",
                       '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                       f'<Relationship Id="rId1" Type="x" Target="{target}"/></Relationships>')
            if sheet_xml is not None:
                z.writestr("xl/worksheets/sheet1.xml", sheet_xml)
        return p

    def test_xxe_external_entity_rejected(self):
        secret = self.path("secret.txt"); write_bytes(secret, b"TOP-SECRET")
        p = self.docx("xxe.docx", f'<?xml version="1.0"?><!DOCTYPE d [<!ENTITY x SYSTEM "file://{secret}">]>' + body("&x;"))
        with self.assertRaisesRegex(DocumentError, "DTD"):
            load_document(p)

    def test_billion_laughs_even_after_padding(self):
        pad = "<!--" + "x" * 20000 + "-->"
        p = self.docx("lol.docx", f'<?xml version="1.0"?>{pad}<!DOCTYPE d [{LOL}]>' + body("&a9;"))
        with self.assertRaisesRegex(DocumentError, "DTD"):
            load_document(p)

    def test_zip_bomb_declared_size(self):
        with mock.patch.object(readers, "MAX_ZIP_MEMBER", 1024):
            p = self.docx("bomb.docx", body("A" * 100_000))
            with self.assertRaisesRegex(DocumentError, "過大"):
                load_document(p)

    def test_zip_bomb_total_size(self):
        p = self.path("many.xlsx")
        with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("xl/workbook.xml", f'<workbook xmlns="{S}" xmlns:r="{R}"><sheets>' + "".join(
                f'<sheet name="s{i}" sheetId="{i}" r:id="rId{i}"/>' for i in range(1, 6)) + "</sheets></workbook>")
            z.writestr("xl/_rels/workbook.xml.rels",
                       '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + "".join(
                           f'<Relationship Id="rId{i}" Type="x" Target="worksheets/s{i}.xml"/>' for i in range(1, 6))
                       + "</Relationships>")
            for i in range(1, 6):
                z.writestr(f"xl/worksheets/s{i}.xml", f'<worksheet xmlns="{S}"><sheetData/></worksheet>' + " " * 5000)
        with mock.patch.object(readers, "MAX_ZIP_TOTAL", 12000):
            with self.assertRaisesRegex(DocumentError, "總大小"):
                load_document(p)

    def test_lying_uncompressed_size(self):
        """申報的解壓大小造假（比實際小）：不可無限解壓，應判定為損毀。"""
        p = self.docx("lie.docx", body("B" * 200_000))
        with open(p, "rb") as fh:
            data = bytearray(fh.read())
        # 改寫本地檔頭（偏移 22）與中央目錄（偏移 24）的未壓縮大小
        lh = data.find(b"PK\x03\x04"); struct.pack_into("<I", data, lh + 22, 100)
        cd = data.find(b"PK\x01\x02"); struct.pack_into("<I", data, cd + 24, 100)
        write_bytes(p, bytes(data))
        with self.assertRaises(DocumentError):
            load_document(p)

    def test_too_many_cells(self):
        rows = "".join(f'<row r="{r}"><c r="A{r}"><v>1</v></c><c r="B{r}"><v>2</v></c></row>' for r in range(1, 101))
        p = self.xlsx("big.xlsx", f'<worksheet xmlns="{S}"><sheetData>{rows}</sheetData></worksheet>')
        with mock.patch.object(readers, "MAX_CELLS", 150):
            with self.assertRaisesRegex(DocumentError, "儲存格"):
                load_document(p)

    def test_garbage_refs_do_not_crash(self):
        p = self.xlsx("bad.xlsx", f'<worksheet xmlns="{S}"><sheetData>'
                                  '<row r="abc"><c r="ZZZZ99999999" t="s"><v>9</v></c><c t="s"><v>-1</v></c></row>'
                                  '<row r="2000000"><c><v>1</v></c></row>'
                                  '<row r="3"><c r="B3" t="s"><v>not-a-number</v></c><c r="C3"><v>7</v></c></row>'
                                  '</sheetData></worksheet>')
        wb = load_document(p).doc
        self.assertEqual({k: v.value for k, v in wb.sheets[0].cells.items()}, {(3, 3): "7"})

    def test_rels_path_traversal_stays_inside_zip(self):
        p = self.xlsx("trav.xlsx", None, target="../../../../etc/passwd")
        with self.assertRaisesRegex(DocumentError, "沒有可讀取的工作表"):
            load_document(p)

    def test_file_size_cap(self):
        p = self.path("big.txt"); write_bytes(p, b"x" * 5000)
        with mock.patch.object(readers, "MAX_FILE_BYTES", 1000):
            with self.assertRaisesRegex(DocumentError, "太大"):
                load_document(p)

    def test_text_char_cap(self):
        p = self.path("long.txt"); write_bytes(p, b"y" * 5000)
        with mock.patch.object(readers, "MAX_TEXT_CHARS", 1000):
            with self.assertRaisesRegex(DocumentError, "超過"):
                load_document(p)

    def test_nul_bytes_rejected_as_text(self):
        p = self.path("bin.txt"); write_bytes(p, b"abc\x00def")
        with self.assertRaisesRegex(DocumentError, "NUL"):
            load_document(p)

    def test_inbox_request_validation(self):
        v = instance.validate_request
        self.assertIsNone(v(["not", "a", "dict"]))
        self.assertIsNone(v({"path": 123}))
        self.assertIsNone(v({"path": "a\x00b"}))
        self.assertEqual(v({"path": "a.sql", "line": "5; rm -rf", "select": 7}),
                         {"path": "a.sql", "line": None, "select": None})
        self.assertEqual(v({"path": "a.sql", "line": True})["line"], None)
        self.assertIsNone(v({"path": "a.sql", "select": "x" * 20000})["select"])

    def test_inbox_oversized_and_broken_requests_discarded(self):
        host = instance.InstanceHost(self.data)
        inbox = os.path.join(self.data, "inbox"); os.makedirs(inbox)
        write_bytes(os.path.join(inbox, "1.json"), b"{" * 10)
        write_bytes(os.path.join(inbox, "2.json"), json.dumps({"path": "x" * 100}).encode() + b" " * 70000)
        write_bytes(os.path.join(inbox, "3.json"), json.dumps({"path": "ok.sql"}).encode())
        self.assertEqual(host.take_requests(), [{"path": "ok.sql", "line": None, "select": None}])
        self.assertEqual(os.listdir(inbox), [])
