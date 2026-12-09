"""產生假文件（只用標準函式庫）：測試與範例共用。內容皆為虛構資料。"""
from __future__ import annotations

import zipfile
from xml.sax.saxutils import escape

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
S_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _write_zip(path: str, members: dict[str, str]) -> None:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, content in members.items():
            zf.writestr(name, content)


# ---------------------------------------------------------------- docx

def _runs(text: str | list[str]) -> str:
    """一段文字可傳入 list，表示拆成多個 run（模擬 Word 的格式切割）。"""
    parts = text if isinstance(text, list) else [text]
    out = []
    for i, part in enumerate(parts):
        rpr = "<w:rPr><w:b/></w:rPr>" if i % 2 else ""
        out.append(f'<w:r>{rpr}<w:t xml:space="preserve">{escape(part)}</w:t></w:r>')
    return "".join(out)


def build_docx(path: str, body: list) -> None:
    """body 元素：字串或字串 list = 段落；("table", [[cell, ...], ...]) = 表格。"""
    xml_body = []
    for item in body:
        if isinstance(item, tuple) and item[0] == "table":
            rows = []
            for row in item[1]:
                cells = "".join(f"<w:tc><w:p>{_runs(c)}</w:p></w:tc>" for c in row)
                rows.append(f"<w:tr>{cells}</w:tr>")
            xml_body.append(f"<w:tbl>{''.join(rows)}</w:tbl>")
        else:
            xml_body.append(f"<w:p>{_runs(item)}</w:p>")
    document = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<w:document xmlns:w="{W_NS}"><w:body>{"".join(xml_body)}<w:sectPr/></w:body></w:document>')
    _write_zip(path, {
        "[Content_Types].xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '</Types>'),
        "_rels/.rels": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '</Relationships>'),
        "word/document.xml": document,
    })


# ---------------------------------------------------------------- xlsx

def _col(n: int) -> str:
    s = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def build_xlsx(path: str, sheets: list[tuple[str, list[list]]]) -> None:
    """sheets: [(名稱, 列資料)]。儲存格可為：
    - str：放入 shared strings
    - ("inline", 文字)：inline string
    - int / float：數字
    - ("f", 公式, 快取值)：公式（不含 =），附快取結果
    - None：空白
    """
    shared: list[str] = []
    shared_idx: dict[str, int] = {}
    sheet_xml = []
    for _, rows in sheets:
        row_xml = []
        for r, row in enumerate(rows, start=1):
            cells = []
            for c, v in enumerate(row, start=1):
                ref = f"{_col(c)}{r}"
                if v is None:
                    continue
                if isinstance(v, str):
                    if v not in shared_idx:
                        shared_idx[v] = len(shared)
                        shared.append(v)
                    cells.append(f'<c r="{ref}" t="s"><v>{shared_idx[v]}</v></c>')
                elif isinstance(v, tuple) and v[0] == "inline":
                    cells.append(f'<c r="{ref}" t="inlineStr"><is><t>{escape(v[1])}</t></is></c>')
                elif isinstance(v, tuple) and v[0] == "f":
                    cached = v[2]
                    t = ' t="str"' if isinstance(cached, str) else ""
                    cells.append(f'<c r="{ref}"{t}><f>{escape(v[1])}</f><v>{escape(str(cached))}</v></c>')
                else:
                    cells.append(f'<c r="{ref}"><v>{v}</v></c>')
            row_xml.append(f'<row r="{r}">{"".join(cells)}</row>')
        sheet_xml.append(f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                         f'<worksheet xmlns="{S_NS}"><sheetData>{"".join(row_xml)}</sheetData></worksheet>')
    members = {
        "[Content_Types].xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            + "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                      for i in range(1, len(sheets) + 1))
            + '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
            '</Types>'),
        "_rels/.rels": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '</Relationships>'),
        "xl/workbook.xml": (
            f'<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="{S_NS}" xmlns:r="{R_NS}"><sheets>'
            + "".join(f'<sheet name="{escape(name)}" sheetId="{i}" r:id="rId{i}"/>'
                      for i, (name, _) in enumerate(sheets, start=1))
            + '</sheets></workbook>'),
        "xl/_rels/workbook.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
                      for i in range(1, len(sheets) + 1))
            + f'<Relationship Id="rId{len(sheets) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
            '</Relationships>'),
        "xl/sharedStrings.xml": (
            f'<?xml version="1.0" encoding="UTF-8"?><sst xmlns="{S_NS}" count="{len(shared)}" uniqueCount="{len(shared)}">'
            + "".join(f'<si><t xml:space="preserve">{escape(s)}</t></si>' for s in shared)
            + '</sst>'),
    }
    for i, xml in enumerate(sheet_xml, start=1):
        members[f"xl/worksheets/sheet{i}.xml"] = xml
    _write_zip(path, members)


# ---------------------------------------------------------------- 範例內容

DOCX_BODY = [
    "專案週報（虛構範例）",
    ["本週完成", "登入頁面", "的欄位驗證與錯誤提示。"],          # 一段拆成三個 run
    "下週預計處理報表匯出與權限設定。",
    ("table", [["項目", "負責人", "狀態"], ["報表匯出", "王小明", "進行中"], ["權限設定", "陳小華", "未開始"]]),
    "風險：測試環境資料不足，可能延後驗收。",
]

XLSX_SHEETS = [
    ("銷售", [
        ["月份", "產品", "數量", "單價", "金額"],
        ["一月", "鍵盤", 10, 500, ("f", "C2*D2", 5000)],
        ["二月", "滑鼠", 25, 300, ("f", "C3*D3", 7500)],
        ["三月", ("inline", "螢幕"), 4, 4200, ("f", "C4*D4", 16800)],
        [None, "合計", ("f", "SUM(C2:C4)", 39), None, ("f", "SUM(E2:E4)", 29300)],
    ]),
    ("庫存", [
        ["品項", "倉庫", "數量"],
        ["鍵盤", "台北", 120],
        ["滑鼠", "台中", 80],
        ["螢幕", "高雄", 15],
    ]),
]

JAVA_SOURCE = """package demo;

/** 虛構範例：計算訂單金額。 */
public class OrderCalculator {
    private static final double TAX_RATE = 0.05;

    public double total(double price, int qty) {
        double subtotal = price * qty;
        return subtotal * (1 + TAX_RATE);
    }
}
"""

SQL_SOURCE = """-- 虛構範例：查詢本月訂單
SELECT o.id, o.customer_name, o.amount
FROM orders o
WHERE o.created_at >= DATE '2026-12-01'
  AND o.status = 'PAID'
ORDER BY o.amount DESC;
"""

TXT_SOURCE = """會議紀錄（虛構範例）
日期：2026-12-01
與會：產品、開發、測試
決議一：下週三前完成登入頁面驗收。
決議二：報表匯出延到下個版本。
"""


def write_samples(folder: str) -> list[str]:
    import os
    os.makedirs(folder, exist_ok=True)
    paths = []
    p = os.path.join(folder, "週報範例.docx"); build_docx(p, DOCX_BODY); paths.append(p)
    p = os.path.join(folder, "銷售範例.xlsx"); build_xlsx(p, XLSX_SHEETS); paths.append(p)
    p = os.path.join(folder, "OrderCalculator.java")
    with open(p, "wb") as fh:
        fh.write(JAVA_SOURCE.encode("utf-8"))
    paths.append(p)
    p = os.path.join(folder, "本月訂單.sql")
    with open(p, "wb") as fh:
        fh.write(SQL_SOURCE.encode("utf-8"))
    paths.append(p)
    p = os.path.join(folder, "會議紀錄_UTF8-BOM.txt")
    with open(p, "wb") as fh:
        fh.write(b"\xef\xbb\xbf" + TXT_SOURCE.replace("\n", "\r\n").encode("utf-8"))
    paths.append(p)
    p = os.path.join(folder, "會議紀錄_CP950.txt")  # 額外：驗證手選 CP950
    with open(p, "wb") as fh:
        fh.write(TXT_SOURCE.replace("\n", "\r\n").encode("cp950"))
    paths.append(p)
    return paths
