"""文件讀取層：只讀取，不修改原檔，不執行文件內容。

- 純文字（.txt／.java／.sql）：UTF-8、UTF-8 BOM；解不開時丟出 NeedEncodingError，由呼叫端請使用者手選 CP950。
- Word（.docx）：以 zipfile + ElementTree 讀 word/document.xml 的段落與表格文字。
- Excel（.xlsx）：以 zipfile + ElementTree 讀工作表、shared strings、inline strings、數字與公式（不計算公式）。
"""
from __future__ import annotations

import hashlib
import io
import os
import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field

TEXT_EXTS = {".txt", ".java", ".sql"}
DOCX_EXTS = {".docx"}
XLSX_EXTS = {".xlsx"}
SUPPORTED_EXTS = TEXT_EXTS | DOCX_EXTS | XLSX_EXTS
LEGACY_EXTS = {".doc": "Word 97-2003（.doc）", ".xls": "Excel 97-2003（.xls）"}

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
MAX_ZIP_MEMBER = 200 * 1024 * 1024  # 單一 XML 解壓後上限，避免異常檔吃光記憶體
MAX_ZIP_TOTAL = 400 * 1024 * 1024   # 一份文件所有 XML 解壓後合計上限（ZIP 炸彈）
MAX_FILE_BYTES = 100 * 1024 * 1024  # 原始檔大小上限
MAX_TEXT_CHARS = 20_000_000         # 正文字元上限（再大 Tkinter 也無法順暢顯示）
MAX_CELLS = 1_000_000               # 整本活頁簿儲存格上限
MAX_ROW, MAX_COL = 1_048_576, 16_384  # Excel 本身的上限

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
S_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


class DocumentError(Exception):
    """文件無法讀取（格式不支援、加密、損毀等）。訊息為給使用者看的繁中說明。"""


class NeedEncodingError(DocumentError):
    """純文字檔無法以 UTF-8 解碼，需要使用者選擇其他編碼（例如 CP950）。"""


@dataclass
class Block:
    """流式文件中的一個區塊（文字檔的一行、Word 的一個段落或表格列）。"""
    start: int
    end: int
    label: str


@dataclass
class FlowDocument:
    """純文字與 Word 共用：整份文件攤平成一段字串，註記以字元位移定位。"""
    kind: str  # "text" 或 "docx"
    text: str
    blocks: list[Block]
    encoding: str | None = None

    def block_index_at(self, offset: int) -> int:
        lo, hi = 0, len(self.blocks) - 1
        while lo < hi:
            mid = (lo + hi + 1) // 2
            if self.blocks[mid].start <= offset:
                lo = mid
            else:
                hi = mid - 1
        return max(lo, 0)


@dataclass
class Cell:
    value: str = ""        # 顯示用的值（字串、數字或公式快取結果）
    formula: str = ""      # 公式本身（不含 =），不計算
    kind: str = ""         # s / inlineStr / n / str / b / e

    @property
    def key(self) -> str:
        """比對內容用：有值用值；沒有快取值的公式用公式本身。"""
        if self.value != "":
            return self.value
        if self.formula:
            return "=" + self.formula
        return ""


@dataclass
class Sheet:
    name: str
    cells: dict[tuple[int, int], Cell] = field(default_factory=dict)  # (列, 欄)，1 起算

    @property
    def max_row(self) -> int:
        return max((r for r, _ in self.cells), default=0)

    @property
    def max_col(self) -> int:
        return max((c for _, c in self.cells), default=0)

    def key(self, r: int, c: int) -> str:
        cell = self.cells.get((r, c))
        return cell.key if cell else ""

    def positions_of(self, key: str) -> list[tuple[int, int]]:
        """內容 → 所在座標（第一次呼叫時建立索引；大工作表重新定位時不必每次掃整張表）。"""
        index = self.__dict__.get("_index")
        if index is None:
            index = {}
            for pos, cell in self.cells.items():
                index.setdefault(cell.key, []).append(pos)
            self.__dict__["_index"] = index
        return index.get(key, [])


@dataclass
class WorkbookDocument:
    kind: str
    sheets: list[Sheet]

    def sheet(self, name: str) -> Sheet | None:
        for s in self.sheets:
            if s.name == name:
                return s
        return None


@dataclass
class LoadedDocument:
    path: str
    sha256: str
    doc: FlowDocument | WorkbookDocument


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def read_file_bytes(path: str) -> bytes:
    """以唯讀二進位模式讀檔。"""
    try:
        with open(path, "rb") as fh:
            return fh.read()
    except FileNotFoundError:
        raise DocumentError(f"找不到檔案：{path}")
    except PermissionError:
        raise DocumentError(f"沒有權限讀取檔案（可能被其他程式鎖定）：{path}")
    except OSError as exc:
        raise DocumentError(f"讀取檔案失敗：{path}\n{exc}")


def load_document(path: str, encoding: str | None = None) -> LoadedDocument:
    ext = os.path.splitext(path)[1].lower()
    if ext in LEGACY_EXTS:
        raise DocumentError(
            f"不支援舊版 {LEGACY_EXTS[ext]} 格式。請在 Office 另存為 "
            f"{'.docx' if ext == '.doc' else '.xlsx'} 後再開啟。")
    if ext not in SUPPORTED_EXTS:
        raise DocumentError(f"不支援的檔案類型：{ext or '（無副檔名）'}。支援 .docx、.xlsx、.java、.txt、.sql。")
    try:
        size = os.path.getsize(path)
    except OSError:
        size = 0
    if size > MAX_FILE_BYTES:
        raise DocumentError(f"檔案太大（{size // (1024 * 1024)} MB），目前上限 {MAX_FILE_BYTES // (1024 * 1024)} MB。")
    data = read_file_bytes(path)
    digest = sha256_bytes(data)
    if ext in TEXT_EXTS:
        doc = parse_text(data, encoding)
    elif ext in DOCX_EXTS:
        doc = parse_docx(data)
    else:
        doc = parse_xlsx(data)
    return LoadedDocument(path=path, sha256=digest, doc=doc)


# ---------------------------------------------------------------- 純文字

def decode_text(data: bytes, encoding: str | None = None) -> tuple[str, str]:
    if encoding:
        try:
            return data.decode(encoding), encoding
        except (UnicodeDecodeError, LookupError) as exc:
            raise DocumentError(f"無法以 {encoding.upper()} 解碼此檔案：{exc}")
    if data.startswith(b"\xef\xbb\xbf"):
        try:
            return data[3:].decode("utf-8"), "utf-8-sig"
        except UnicodeDecodeError as exc:
            raise NeedEncodingError(f"檔案有 UTF-8 BOM 但內容不是有效的 UTF-8：{exc}")
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        raise DocumentError("偵測到 UTF-16 編碼，目前只支援 UTF-8、UTF-8 BOM 與 CP950。")
    try:
        return data.decode("utf-8"), "utf-8"
    except UnicodeDecodeError:
        raise NeedEncodingError("此檔案不是有效的 UTF-8，可能是 CP950（Big5）編碼。")


def parse_text(data: bytes, encoding: str | None = None) -> FlowDocument:
    text, used = decode_text(data, encoding)
    if "\x00" in text:
        raise DocumentError("檔案含有 NUL 字元，看起來不是純文字檔。")
    if len(text) > MAX_TEXT_CHARS:
        raise DocumentError(f"文字內容超過 {MAX_TEXT_CHARS:,} 字，無法順暢顯示。")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    blocks = []
    pos = 0
    for i, line in enumerate(text.split("\n"), start=1):
        blocks.append(Block(pos, pos + len(line), f"第 {i} 行"))
        pos += len(line) + 1
    return FlowDocument(kind="text", text=text, blocks=blocks, encoding=used)


# ---------------------------------------------------------------- OOXML 共用

def _open_ooxml(data: bytes, label: str) -> zipfile.ZipFile:
    if data.startswith(OLE_MAGIC):
        raise DocumentError(
            f"這個{label}檔是加密（設有開啟密碼）或其實是舊版格式，無法讀取。"
            "請移除密碼或另存為新版格式後再開啟。")
    try:
        return zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile:
        raise DocumentError(f"{label}檔已損毀或不是有效的 Office Open XML 檔案。")


def _read_raw(zf: zipfile.ZipFile, name: str, required: bool = True) -> bytes | None:
    """讀出 ZIP 內的一個 XML。檢查申報大小與合計大小（ZIP 炸彈），並拒絕任何 DTD／實體宣告（XXE）。"""
    try:
        info = zf.getinfo(name)
    except KeyError:
        if required:
            raise DocumentError(f"文件缺少必要內容：{name}")
        return None
    if info.file_size > MAX_ZIP_MEMBER:
        raise DocumentError(f"文件內容過大，無法讀取：{name}")
    used = getattr(zf, "_sidenotes_used", 0) + info.file_size
    if used > MAX_ZIP_TOTAL:
        raise DocumentError("文件解壓後總大小超過上限，可能是異常或惡意檔案。")
    zf._sidenotes_used = used
    try:
        raw = zf.read(info)  # zipfile 最多只輸出申報的大小，申報造假也不會無限解壓
    except (zipfile.BadZipFile, RuntimeError, OSError, EOFError, ValueError) as exc:
        raise DocumentError(f"文件內容損毀或已加密：{name}（{exc}）")
    if b"<!DOCTYPE" in raw or b"<!ENTITY" in raw:  # 整份掃描，不只開頭
        raise DocumentError(f"文件含不允許的 XML 宣告（DTD／實體）：{name}")
    return raw


def _read_xml(zf: zipfile.ZipFile, name: str, required: bool = True):
    raw = _read_raw(zf, name, required)
    if raw is None:
        return None
    try:
        return ET.fromstring(raw)
    except ET.ParseError as exc:
        raise DocumentError(f"文件 XML 格式錯誤：{name}（{exc}）")


def _rels(zf: zipfile.ZipFile, rels_name: str, base_dir: str) -> dict[str, str]:
    root = _read_xml(zf, rels_name, required=False)
    out: dict[str, str] = {}
    if root is None:
        return out
    for rel in root.findall(f"{{{PKG_REL_NS}}}Relationship"):
        target = rel.get("Target", "")
        if rel.get("TargetMode") == "External":
            continue
        if target.startswith("/"):
            path = target.lstrip("/")
        else:
            path = posixpath.normpath(posixpath.join(base_dir, target))
        out[rel.get("Id", "")] = path
    return out


# ---------------------------------------------------------------- Word

def _w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def _iter_skip_textboxes(el):
    """依序走訪段落內元素，略過文字方塊（w:txbxContent，目前不支援）。"""
    for child in el:
        if child.tag == _w("txbxContent"):
            continue
        yield child
        yield from _iter_skip_textboxes(child)


def _paragraph_text(p) -> str:
    parts = []
    for el in _iter_skip_textboxes(p):
        tag = el.tag
        if tag == _w("t"):
            parts.append(el.text or "")
        elif tag == _w("tab"):
            parts.append("\t")
        elif tag in (_w("br"), _w("cr")):
            parts.append(" ")
        elif tag == _w("noBreakHyphen"):
            parts.append("-")
    return "".join(parts)


def parse_docx(data: bytes) -> FlowDocument:
    zf = _open_ooxml(data, " Word ")
    with zf:
        root = _read_xml(zf, "word/document.xml")
    body = root.find(_w("body"))
    if body is None:
        raise DocumentError("Word 文件缺少本文（w:body）。")
    lines: list[tuple[str, str]] = []
    counters = {"p": 0, "tbl": 0}

    def walk(container):
        for child in container:
            if child.tag == _w("p"):
                counters["p"] += 1
                lines.append((_paragraph_text(child), f"第 {counters['p']} 段"))
            elif child.tag == _w("tbl"):
                counters["tbl"] += 1
                t_no = counters["tbl"]
                for r_no, tr in enumerate(child.findall(_w("tr")), start=1):
                    cells = []
                    for tc in tr.findall(_w("tc")):
                        cells.append(" ".join(_paragraph_text(p) for p in tc.iter(_w("p"))))
                    lines.append((" | ".join(cells), f"表格 {t_no} 第 {r_no} 列"))
            elif child.tag == _w("sdt"):
                content = child.find(_w("sdtContent"))
                if content is not None:
                    walk(content)
    walk(body)
    text_parts, blocks, pos = [], [], 0
    for line, label in lines:
        blocks.append(Block(pos, pos + len(line), label))
        text_parts.append(line)
        pos += len(line) + 1
    text = "\n".join(text_parts)
    if len(text) > MAX_TEXT_CHARS:
        raise DocumentError(f"Word 文字內容超過 {MAX_TEXT_CHARS:,} 字，無法順暢顯示。")
    return FlowDocument(kind="docx", text=text, blocks=blocks)


# ---------------------------------------------------------------- Excel

def _s(tag: str) -> str:
    return f"{{{S_NS}}}{tag}"


_CELL_REF = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")


def col_to_num(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def num_to_col(n: int) -> str:
    s = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def cell_name(r: int, c: int) -> str:
    return f"{num_to_col(c)}{r}"


def range_name(r1: int, c1: int, r2: int, c2: int) -> str:
    a = cell_name(r1, c1)
    return a if (r1, c1) == (r2, c2) else f"{a}:{cell_name(r2, c2)}"


def _si_text(si) -> str:
    # 只取 t（含 r/t），略過注音 rPh
    parts = []
    t = si.find(_s("t"))
    if t is not None:
        parts.append(t.text or "")
    for r in si.findall(_s("r")):
        rt = r.find(_s("t"))
        if rt is not None:
            parts.append(rt.text or "")
    return "".join(parts)


def _format_number(raw: str) -> str:
    try:
        f = float(raw)
    except ValueError:
        return raw
    if f.is_integer() and abs(f) < 1e15:
        return str(int(f))
    return repr(f) if len(raw) > 17 else raw


def parse_xlsx(data: bytes) -> WorkbookDocument:
    zf = _open_ooxml(data, " Excel ")
    with zf:
        wb = _read_xml(zf, "xl/workbook.xml")
        rels = _rels(zf, "xl/_rels/workbook.xml.rels", "xl")
        shared: list[str] = []
        ss_path = "xl/sharedStrings.xml"
        sst = _read_xml(zf, ss_path, required=False)
        if sst is not None:
            shared = [_si_text(si) for si in sst.findall(_s("si"))]
        sheets_el = wb.find(_s("sheets"))
        if sheets_el is None:
            raise DocumentError("Excel 活頁簿中沒有工作表。")
        sheets: list[Sheet] = []
        for sh in sheets_el.findall(_s("sheet")):
            name = sh.get("name", "")
            rid = sh.get(f"{{{R_NS}}}id", "")
            target = rels.get(rid)
            if not target:
                continue
            raw = _read_raw(zf, target, required=False)
            if raw is None:  # 例如圖表工作表
                continue
            budget = MAX_CELLS - sum(len(x.cells) for x in sheets)
            sheets.append(_parse_sheet(name, raw, shared, budget))
    if not sheets:
        raise DocumentError("Excel 活頁簿中沒有可讀取的工作表。")
    return WorkbookDocument(kind="xlsx", sheets=sheets)


def _safe_int(text, default: int) -> int:
    try:
        return int(text)
    except (TypeError, ValueError):
        return default


def _iter_rows(raw: bytes, sheet_name: str):
    """串流讀取工作表：一次只保留一列，讀完就清掉，避免大型工作表整棵 XML 樹佔滿記憶體。"""
    import io
    try:
        for _, el in ET.iterparse(io.BytesIO(raw), events=("end",)):
            if el.tag == _s("row"):
                yield el
                el.clear()
    except ET.ParseError as exc:
        raise DocumentError(f"工作表「{sheet_name}」XML 格式錯誤（{exc}）")


def _parse_sheet(name: str, xml_bytes: bytes, shared: list[str], budget: int = MAX_CELLS) -> Sheet:
    sheet = Sheet(name=name)
    row_no = 0
    for row in _iter_rows(xml_bytes, name):
        row_no = _safe_int(row.get("r"), row_no + 1)
        col_no = 0
        for c in row.findall(_s("c")):
            ref = c.get("r")
            m = _CELL_REF.match(ref or "")
            if m:
                col_no = col_to_num(m.group(1))
                r = int(m.group(2))
            else:
                col_no += 1
                r = row_no
            if not (1 <= r <= MAX_ROW and 1 <= col_no <= MAX_COL):
                continue  # 超出 Excel 範圍的異常參照：略過
            t = c.get("t", "n")
            f_el = c.find(_s("f"))
            formula = ""
            if f_el is not None:
                formula = f_el.text or ""
                if not formula and f_el.get("t") == "shared":
                    formula = f"（共用公式 #{f_el.get('si', '')}）"
            v_el = c.find(_s("v"))
            raw = v_el.text if v_el is not None and v_el.text is not None else ""
            if t == "s":
                idx = _safe_int(raw, -1)
                value = shared[idx] if 0 <= idx < len(shared) else ""
            elif t == "inlineStr":
                is_el = c.find(_s("is"))
                value = _si_text(is_el) if is_el is not None else ""
            elif t == "b":
                value = "TRUE" if raw == "1" else ("FALSE" if raw == "0" else raw)
            elif t in ("str", "e"):
                value = raw
            else:
                value = _format_number(raw) if raw else ""
            if value == "" and not formula:
                continue
            sheet.cells[(r, col_no)] = Cell(value=value, formula=formula, kind=t)
            if len(sheet.cells) > budget:
                raise DocumentError(f"活頁簿超過 {MAX_CELLS:,} 個有內容的儲存格，目前無法開啟。"
                                    "請只保留需要註記的工作表後另存再試。")
    return sheet
