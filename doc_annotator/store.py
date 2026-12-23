"""註記儲存層：JSON 檔，同目錄暫存檔 + os.replace 原子替換。

讀取失敗時進入「唯讀保護」狀態，之後的儲存一律拒絕，絕不以空資料覆蓋既有檔案。
"""
from __future__ import annotations

import copy
import json
import os
import re
import shutil
import tempfile
import time
import uuid
from dataclasses import dataclass, field, asdict
from datetime import datetime, timezone

APP_DIR_NAME = "DocSideNotes"
STORE_FILE_NAME = "annotations.json"
LOCK_FILE_NAME = "annotations.lock"
LOCK_TIMEOUT = 5.0      # 等鎖最多秒數
LOCK_STALE = 30.0       # 超過這麼久的鎖視為殘留（程式當掉留下的）
SCHEMA_VERSION = 1
ENV_DATA_DIR = "DOC_SIDENOTES_DATA_DIR"

DEFAULT_PRESET_TAGS = ["待確認", "Bug", "問題", "TODO"]
MAX_TAG_LEN = 40

BACKUP_DIR_NAME = "backups"
SETTINGS_FILE_NAME = "settings.json"
DEFAULT_BACKUP_KEEP = 20
TAG_COLORS = ["#ff9500", "#ff3b30", "#af52de", "#007aff", "#34c759", "#5ac8fa", "#ff2d55", "#8e8e93"]  # iOS 系統色
DEFAULT_SETTINGS = {"theme": "light", "backup_keep": DEFAULT_BACKUP_KEEP, "backup_enabled": True}

STATUS_OPEN = "open"
STATUS_RESOLVED = "resolved"


# 讀取註記檔時可能遇到的錯誤；RecursionError 是巢狀過深的 JSON
READ_ERRORS = (OSError, ValueError, TypeError, RecursionError)


class StoreError(Exception):
    """註記檔讀寫失敗。訊息為給使用者看的繁中說明。"""


class ConflictError(StoreError):
    """另一個視窗剛改過或刪掉同一則註記，這次沒有寫入任何東西。"""


def default_data_dir() -> str:
    env = os.environ.get(ENV_DATA_DIR)
    if env:
        return env
    base = os.environ.get("LOCALAPPDATA")
    if not base:
        base = os.path.join(os.path.expanduser("~"), ".local", "share")
    return os.path.join(base, APP_DIR_NAME)


def normalize_path(path: str) -> str:
    """文件識別鍵：絕對路徑、解析符號連結、Windows 下不分大小寫與斜線方向。"""
    return os.path.normcase(os.path.realpath(os.path.abspath(path)))


def normalize_tags(tags, known: list[str] | None = None) -> list[str]:
    """去頭尾空白、去逗號與換行、不分大小寫去重；若與既有標籤只差大小寫，沿用既有寫法。"""
    known_map = {k.casefold(): k for k in (known or [])}
    out, seen = [], set()
    for t in tags or []:
        t = " ".join(str(t).replace(",", " ").replace("，", " ").split())[:MAX_TAG_LEN]
        if not t:
            continue
        key = t.casefold()
        if key in seen:
            continue
        seen.add(key)
        out.append(known_map.get(key, t))
    return out


def _atomic_write_json(path: str, data) -> None:
    d = os.path.dirname(path)
    os.makedirs(d, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".tmp-", suffix=".json", dir=d)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
            json.dump(data, fh, ensure_ascii=False, indent=1)
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(tmp, path)
    except BaseException:
        try:
            os.unlink(tmp)
        except OSError:
            pass
        raise


def load_settings(data_dir: str | None = None) -> dict:
    """介面設定（深色模式、備份份數）。讀不到就用預設值，絕不影響註記檔。"""
    path = os.path.join(data_dir or default_data_dir(), SETTINGS_FILE_NAME)
    out = dict(DEFAULT_SETTINGS)
    try:
        with open(path, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        if isinstance(data, dict):
            if data.get("theme") in ("light", "dark"):
                out["theme"] = data["theme"]
            if isinstance(data.get("backup_keep"), int) and 1 <= data["backup_keep"] <= 200:
                out["backup_keep"] = data["backup_keep"]
            if isinstance(data.get("backup_enabled"), bool):
                out["backup_enabled"] = data["backup_enabled"]
    except (OSError, ValueError):
        pass
    return out


def save_settings(settings: dict, data_dir: str | None = None) -> None:
    path = os.path.join(data_dir or default_data_dir(), SETTINGS_FILE_NAME)
    try:
        _atomic_write_json(path, {k: settings.get(k, v) for k, v in DEFAULT_SETTINGS.items()})
    except OSError:
        pass  # 設定只是便利功能


def now_iso() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


@dataclass
class Annotation:
    id: str
    doc_key: str
    comment: str
    status: str                 # open / resolved（處理狀態，與定位狀態分開）
    created_at: str
    updated_at: str
    original_excerpt: str       # 最初摘錄，永不改變
    original_anchor: dict       # 最初定位資料，永不改變
    anchor: dict                # 目前綁定的定位資料（含綁定時的文件雜湊）
    bound_at: str
    rebind_history: list = field(default_factory=list)
    doc_path: str = ""          # 顯示用的原始路徑
    tags: list = field(default_factory=list)

    @classmethod
    def new(cls, doc_key: str, doc_path: str, comment: str, excerpt: str, anchor: dict,
            tags: list | None = None) -> "Annotation":
        ts = now_iso()
        return cls(id=str(uuid.uuid4()), doc_key=doc_key, comment=comment, status=STATUS_OPEN,
                   created_at=ts, updated_at=ts, original_excerpt=excerpt,
                   original_anchor=copy.deepcopy(anchor), anchor=copy.deepcopy(anchor),
                   bound_at=ts, doc_path=doc_path, tags=list(tags or []))

    @staticmethod
    def check(d) -> None:
        """檢查註記檔裡的一則註記；結構不對就丟 ValueError，不要等到顯示時才出錯。"""
        if not isinstance(d, dict):
            raise ValueError("註記不是物件")
        for name in ("id", "doc_key", "comment", "status", "created_at", "updated_at", "original_excerpt", "bound_at"):
            if not isinstance(d.get(name), str):
                raise ValueError(f"註記的 {name} 欄位格式錯誤")
        for name in ("original_anchor", "anchor"):
            if not isinstance(d.get(name), dict):
                raise ValueError(f"註記的 {name} 欄位格式錯誤")
        for name, kind in (("tags", str), ("rebind_history", dict)):
            values = d.get(name, [])
            if not isinstance(values, list) or not all(isinstance(v, kind) for v in values):
                raise ValueError(f"註記的 {name} 欄位格式錯誤")
        if not isinstance(d.get("doc_path", ""), str):
            raise ValueError("註記的 doc_path 欄位格式錯誤")

    @classmethod
    def from_dict(cls, d: dict) -> "Annotation":
        known = {f for f in cls.__dataclass_fields__}
        return cls(**{k: v for k, v in d.items() if k in known})

    def to_dict(self) -> dict:
        return asdict(self)


class AnnotationStore:
    def __init__(self, data_dir: str | None = None):
        self.data_dir = data_dir or default_data_dir()
        self.path = os.path.join(self.data_dir, STORE_FILE_NAME)
        self._data: dict = {"version": SCHEMA_VERSION, "documents": {}}
        self.load_error: str | None = None
        self.backup_dir = os.path.join(self.data_dir, BACKUP_DIR_NAME)
        self.backup_keep = DEFAULT_BACKUP_KEEP
        self.backup_enabled = True

    # ------------------------------------------------------------ 讀寫
    def load(self) -> None:
        """讀取註記檔。失敗時記錄 load_error 並保持唯讀保護，不清空也不覆蓋檔案。"""
        self.load_error = None
        self._data = self._read_disk()

    def _read_disk(self) -> dict:
        if not os.path.exists(self.path):
            return {"version": SCHEMA_VERSION, "documents": {}}
        try:
            with open(self.path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            data = self._validate(data)
        except READ_ERRORS as exc:
            self.load_error = (f"註記檔讀取失敗，已停止寫入以保護既有資料。\n檔案：{self.path}\n原因：{exc}\n"
                               "請先備份並修復此檔案後再重新啟動，或從「備份與還原」還原較早的備份。")
            raise StoreError(self.load_error)
        return data

    @staticmethod
    def _validate(data) -> dict:
        if not isinstance(data, dict) or not isinstance(data.get("documents"), dict):
            raise ValueError("缺少 documents 欄位")
        if data.get("version", 0) > SCHEMA_VERSION:
            raise ValueError(f"註記檔版本 {data.get('version')} 比本程式新")
        for key, entry in data["documents"].items():
            if not isinstance(entry, dict) or not isinstance(entry.setdefault("annotations", []), list):
                raise ValueError(f"文件資料格式錯誤：{key}")
            for note in entry["annotations"]:
                Annotation.check(note)
        colors = data.get("tag_colors", {})
        if not isinstance(colors, dict) or not all(isinstance(c, str) for c in colors.values()):
            raise ValueError("tag_colors 欄位格式錯誤")
        return data

    def reload(self) -> None:
        """重讀磁碟上的註記檔（其他視窗可能剛寫入）。讀取失敗時保留記憶體內容並進入唯讀保護。"""
        self._data = self._read_disk()

    # ------------------------------------------------------------ 鎖檔（多個視窗同時寫入時排隊）
    def _acquire_lock(self) -> str:
        os.makedirs(self.data_dir, exist_ok=True)
        lock = os.path.join(self.data_dir, LOCK_FILE_NAME)
        deadline = time.monotonic() + LOCK_TIMEOUT
        while True:
            try:
                fd = os.open(lock, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                os.write(fd, str(os.getpid()).encode())
                os.close(fd)
                return lock
            except FileExistsError:
                try:
                    if time.time() - os.path.getmtime(lock) > LOCK_STALE:
                        # 先改名再刪：兩個視窗同時發現殘留鎖時，只有一個改名會成功，不會誤刪對方剛建立的新鎖
                        stale = f"{lock}.{uuid.uuid4().hex}.stale"
                        os.rename(lock, stale)
                        os.unlink(stale)
                        continue
                except OSError:
                    pass
                if time.monotonic() > deadline:
                    raise StoreError(f"註記檔正被其他視窗使用中，請稍後再試。\n鎖檔：{lock}")
                time.sleep(0.05)
            except OSError as exc:
                raise StoreError(f"無法建立鎖檔：{lock}\n原因：{exc}")

    @property
    def writable(self) -> bool:
        return self.load_error is None

    def save(self) -> None:
        if not self.writable:
            raise StoreError("註記檔先前讀取失敗，為避免覆蓋既有資料，目前不允許儲存。\n" + (self.load_error or ""))
        try:
            os.makedirs(self.data_dir, exist_ok=True)
            payload = json.dumps(self._data, ensure_ascii=False, indent=1)
            fd, tmp = tempfile.mkstemp(prefix=".annotations-", suffix=".tmp", dir=self.data_dir)
            try:
                with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
                    fh.write(payload)
                    fh.flush()
                    os.fsync(fh.fileno())
                os.replace(tmp, self.path)
            except BaseException:
                try:
                    os.unlink(tmp)
                except OSError:
                    pass
                raise
        except OSError as exc:
            raise StoreError(f"註記儲存失敗，既有註記檔未被更動。\n檔案：{self.path}\n原因：{exc}")

    def _commit(self, mutate) -> None:
        """取得鎖 → 重讀磁碟最新內容 → 修改 → 儲存 → 釋放鎖。
        這樣同時開著好幾個視窗也不會互相覆蓋；任何一步失敗，記憶體內容回到修改前。"""
        if not self.writable:
            raise StoreError("註記檔先前讀取失敗，為避免覆蓋既有資料，目前不允許儲存。\n" + (self.load_error or ""))
        backup = self._data  # 不必深拷貝：下面會改用磁碟重讀的新物件，失敗時直接換回舊物件
        lock = self._acquire_lock()
        try:
            self._data = self._read_disk()
            mutate()
            self.save()
        except ConflictError:
            raise  # 還沒改任何東西；留下剛重讀的最新內容，使用者重新編輯時才看得到
        except BaseException:
            self._data = backup
            raise
        finally:
            try:
                os.unlink(lock)
            except OSError:
                pass

    # ------------------------------------------------------------ 文件設定
    def _doc_entry(self, doc_key: str, create: bool = False) -> dict | None:
        docs = self._data["documents"]
        if doc_key not in docs and create:
            docs[doc_key] = {"annotations": [], "encoding": None}
        return docs.get(doc_key)

    def get_encoding(self, doc_key: str) -> str | None:
        entry = self._doc_entry(doc_key)
        return entry.get("encoding") if entry else None

    def set_encoding(self, doc_key: str, encoding: str | None) -> None:
        if self.get_encoding(doc_key) == encoding:
            return
        self._commit(lambda: self._doc_entry(doc_key, create=True).__setitem__("encoding", encoding))

    # ------------------------------------------------------------ 註記
    def list(self, doc_key: str) -> list[Annotation]:
        entry = self._doc_entry(doc_key)
        if not entry:
            return []
        return [Annotation.from_dict(a) for a in entry.get("annotations", [])]

    def get(self, doc_key: str, ann_id: str) -> Annotation | None:
        for a in self.list(doc_key):
            if a.id == ann_id:
                return a
        return None

    def add(self, ann: Annotation) -> None:
        ann.tags = normalize_tags(ann.tags, self.all_tags())
        self._commit(lambda: self._doc_entry(ann.doc_key, create=True)["annotations"].append(ann.to_dict()))

    def _update(self, doc_key: str, ann_id: str, change) -> Annotation:
        """change 只改剛從磁碟重讀的那一則裡、這次要動的欄位。
        不可以把記憶體裡的整則寫回去：另一個視窗剛改的欄位會被舊資料蓋掉。"""
        def mutate():
            entry = self._doc_entry(doc_key) or {"annotations": []}
            note = next((a for a in entry["annotations"] if a["id"] == ann_id), None)
            if note is None:
                raise ConflictError("找不到這則註記，可能已在另一個視窗刪除。")
            change(note)
            note["updated_at"] = now_iso()
        self._commit(mutate)
        return self._require(doc_key, ann_id)

    def update_comment(self, doc_key: str, ann_id: str, comment: str, tags: list | None = None,
                       seen: Annotation | None = None) -> Annotation:
        """改留言（與標籤）；不動定位資料。tags 為 None 表示標籤不變。
        seen 是使用者開始編輯時看到的那一則；同一個欄位已被另一個視窗改掉時不覆蓋，丟 ConflictError。"""
        seen = seen or self._require(doc_key, ann_id)

        def change(note):
            new = {"comment": comment}
            if tags is not None:
                new["tags"] = normalize_tags(tags, self.all_tags())
            old = {"comment": seen.comment, "tags": seen.tags}
            new = {name: value for name, value in new.items() if value != old[name]}  # 沒改的欄位不寫
            if any(note.get(name, []) not in (old[name], value) for name, value in new.items()):
                raise ConflictError("另一個視窗剛改過這則註記，這次沒有儲存，以免蓋掉它。\n"
                                    "請先複製你打的內容，按取消後重新編輯，就會看到最新內容。")
            note.update(new)
        return self._update(doc_key, ann_id, change)

    # ------------------------------------------------------------ 跨文件查詢（標籤）
    def all_annotations(self) -> list[Annotation]:
        out = []
        for entry in self._data["documents"].values():
            out.extend(Annotation.from_dict(a) for a in entry.get("annotations", []))
        return out

    def tag_counts(self) -> dict[str, int]:
        counts: dict[str, int] = {}
        for a in self.all_annotations():
            for t in a.tags:
                counts[t] = counts.get(t, 0) + 1
        return counts

    def all_tags(self) -> list[str]:
        """用過的標籤（依使用次數排序）＋預設常用標籤。"""
        counts = self.tag_counts()
        used = sorted(counts, key=lambda t: (-counts[t], t.casefold()))
        lower = {t.casefold() for t in used}
        return used + [t for t in DEFAULT_PRESET_TAGS if t.casefold() not in lower]

    def query(self, tags: list[str] | None = None, mode: str = "all", include_resolved: bool = True) -> list[Annotation]:
        """依標籤篩選所有文件的註記。mode="all" 同時符合；mode="any" 符合任一。"""
        want = {t.casefold() for t in (tags or [])}
        out = []
        for a in self.all_annotations():
            if not include_resolved and a.status == STATUS_RESOLVED:
                continue
            have = {t.casefold() for t in a.tags}
            if want:
                if mode == "any" and not (want & have):
                    continue
                if mode != "any" and not want <= have:
                    continue
            out.append(a)
        out.sort(key=lambda a: a.created_at, reverse=True)
        return out

    def set_status(self, doc_key: str, ann_id: str, status: str) -> Annotation:
        if status not in (STATUS_OPEN, STATUS_RESOLVED):
            raise ValueError(status)
        return self._update(doc_key, ann_id, lambda note: note.update(status=status))

    def rebind(self, doc_key: str, ann_id: str, new_anchor: dict) -> Annotation:
        """改綁到新位置；保留同一 UUID、留言、處理狀態與最初摘錄。"""
        ts = now_iso()

        def change(note):
            note.setdefault("rebind_history", []).append(
                {"anchor": note["anchor"], "bound_at": note["bound_at"], "replaced_at": ts})
            note.update(anchor=copy.deepcopy(new_anchor), bound_at=ts)
        return self._update(doc_key, ann_id, change)

    def delete(self, doc_key: str, ann_id: str) -> None:
        try:
            self.backup("刪除前")
        except StoreError:
            pass  # 備份失敗不擋刪除；刪除本身仍走原子寫入

        def mutate():
            entry = self._doc_entry(doc_key)
            if entry is not None:
                entry["annotations"] = [a for a in entry["annotations"] if a["id"] != ann_id]
        self._commit(mutate)

    def _require(self, doc_key: str, ann_id: str) -> Annotation:
        ann = self.get(doc_key, ann_id)
        if ann is None:
            raise StoreError("找不到這則註記，可能已被刪除。")
        return ann

    # ------------------------------------------------------------ 標籤管理
    def tag_color(self, tag: str) -> str | None:
        colors = self._data.get("tag_colors") or {}
        for k, v in colors.items():
            if k.casefold() == tag.casefold():
                return v
        return None

    def set_tag_color(self, tag: str, color: str | None) -> None:
        if color is not None and not re.fullmatch(r"#[0-9a-fA-F]{6}", color):
            raise ValueError(color)
        def mutate():
            colors = self._data.setdefault("tag_colors", {})
            for k in [k for k in colors if k.casefold() == tag.casefold()]:
                del colors[k]
            if color:
                colors[tag] = color
        self._commit(mutate)

    def rename_tag(self, old: str, new: str) -> int:
        """把標籤 old 改成 new；new 已存在時等於合併。回傳改了幾則註記。改之前自動備份。"""
        new_norm = normalize_tags([new])
        if not new_norm:
            raise StoreError("新標籤名稱不可空白。")
        new = new_norm[0]
        if old.casefold() == new.casefold() and old == new:
            return 0
        count = 0
        self.backup("改標籤前")

        def mutate():
            nonlocal count
            count = 0
            existing = [t for t in self.tag_counts() if t.casefold() != old.casefold()]
            for entry in self._data["documents"].values():
                for a in entry.get("annotations", []):
                    tags = a.get("tags") or []
                    if any(t.casefold() == old.casefold() for t in tags):
                        replaced = [new if t.casefold() == old.casefold() else t for t in tags]
                        a["tags"] = normalize_tags(replaced, [new] + existing)
                        a["updated_at"] = now_iso()
                        count += 1
            colors = self._data.setdefault("tag_colors", {})
            old_color = None
            for k in [k for k in colors if k.casefold() == old.casefold()]:
                old_color = colors.pop(k)
            if old_color and not any(k.casefold() == new.casefold() for k in colors):
                colors[new] = old_color
        self._commit(mutate)
        return count

    def merge_tags(self, sources: list[str], target: str) -> int:
        total = 0
        for s in sources:
            if s.casefold() != target.casefold():
                total += self.rename_tag(s, target)
        return total

    # ------------------------------------------------------------ 備份與還原
    def backup(self, reason: str = "手動") -> str | None:
        """把目前的註記檔複製一份到 backups/，只保留最近 backup_keep 份。沒有註記檔或關閉備份時回傳 None。"""
        if not self.backup_enabled or not os.path.exists(self.path):
            return None
        os.makedirs(self.backup_dir, exist_ok=True)
        latest = self.list_backups(count=False)[:1]
        if latest:
            import filecmp
            try:
                if filecmp.cmp(self.path, latest[0]["path"], shallow=False):
                    return latest[0]["path"]  # 內容與最近一份相同，不重複備份
            except OSError:
                pass
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
        safe = re.sub(r"[^0-9A-Za-z\u4e00-\u9fff]", "", reason)[:20] or "備份"
        dest = os.path.join(self.backup_dir, f"annotations-{stamp}-{safe}.json")
        try:
            shutil.copy2(self.path, dest)
        except OSError as exc:
            raise StoreError(f"備份失敗：{exc}")
        self._prune_backups()
        return dest

    def _prune_backups(self) -> None:
        items = self.list_backups(count=False)
        for b in items[self.backup_keep:]:
            try:
                os.unlink(b["path"])
            except OSError:
                pass

    def list_backups(self, count: bool = True) -> list[dict]:
        """新到舊。每筆：path、time（datetime）、reason、notes（註記則數；檔案壞掉為 None）。"""
        out = []
        try:
            names = os.listdir(self.backup_dir)
        except OSError:
            return out
        for n in names:
            m = re.fullmatch(r"annotations-(\d{8}-\d{6})-(\d+)-(.*)\.json", n)
            if not m:
                continue
            try:
                t = datetime.strptime(m.group(1) + m.group(2)[:6].ljust(6, "0"), "%Y%m%d-%H%M%S%f")
            except ValueError:
                continue
            item = {"path": os.path.join(self.backup_dir, n), "time": t, "reason": m.group(3), "notes": None}
            out.append(item)
        out.sort(key=lambda b: b["time"], reverse=True)
        if count:
            for b in out:
                try:
                    with open(b["path"], "r", encoding="utf-8") as fh:
                        data = self._validate(json.load(fh))
                    b["notes"] = sum(len(e["annotations"]) for e in data["documents"].values())
                except READ_ERRORS:
                    b["notes"] = None
        return out

    def restore(self, backup_path: str) -> None:
        """用備份取代目前的註記檔。先驗證備份，再把目前狀態備份一份（還原也能反悔）。
        目前註記檔壞掉（唯讀保護）時也可以還原，這是救資料的出口。"""
        try:
            with open(backup_path, "r", encoding="utf-8") as fh:
                data = self._validate(json.load(fh))
        except READ_ERRORS as exc:
            raise StoreError(f"這份備份無法讀取，未做任何變更。\n原因：{exc}")
        if os.path.exists(self.path):
            os.makedirs(self.backup_dir, exist_ok=True)
            stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
            shutil.copy2(self.path, os.path.join(self.backup_dir, f"annotations-{stamp}-還原前.json"))
        lock = self._acquire_lock()
        try:
            self.load_error = None
            self._data = data
            self.save()
        finally:
            try:
                os.unlink(lock)
            except OSError:
                pass
        self._prune_backups()

    # ------------------------------------------------------------ 檔案搬家後重新連結
    def documents(self) -> list[dict]:
        """每份有註記的文件：key、path、notes、exists。"""
        out = []
        for key, entry in self._data["documents"].items():
            anns = entry.get("annotations", [])
            if not anns:
                continue
            path = anns[0].get("doc_path") or key
            out.append({"key": key, "path": path, "notes": len(anns), "exists": os.path.exists(path)})
        out.sort(key=lambda d: d["path"].casefold())
        return out

    def plan_relink(self, old_dir: str, new_dir: str, only_missing: bool = True) -> list[dict]:
        """預覽：舊資料夾底下的文件換到新資料夾。先照相對路徑對應；對不到再到新資料夾找同檔名（唯一才採用）。
        每筆：key、old、new（None 表示找不到）、notes、how。"""
        old_n = os.path.normcase(os.path.abspath(old_dir)).rstrip("\\/")
        new_abs = os.path.abspath(new_dir)
        by_name: dict[str, list[str]] | None = None
        plan = []
        for d in self.documents():
            if only_missing and d["exists"]:
                continue
            p = os.path.normcase(os.path.abspath(d["path"]))
            if not (p == old_n or p.startswith(old_n + os.sep)):
                continue
            rel = os.path.abspath(d["path"])[len(old_n) + 1:]
            cand = os.path.join(new_abs, rel)
            how = "相同相對路徑"
            if not os.path.isfile(cand):
                if by_name is None:
                    by_name = {}
                    for root, _dirs, files in os.walk(new_abs):
                        for f in files:
                            by_name.setdefault(f.casefold(), []).append(os.path.join(root, f))
                hits = by_name.get(os.path.basename(d["path"]).casefold(), [])
                if len(hits) == 1:
                    cand, how = hits[0], "同檔名"
                else:
                    cand, how = None, ("新位置找不到" if not hits else f"新位置有 {len(hits)} 個同名檔，請個別指定")
            plan.append({"key": d["key"], "old": d["path"], "new": cand, "notes": d["notes"], "how": how})
        return plan

    def relink(self, moves: list[tuple[str, str]]) -> int:
        """moves：[(舊 doc_key, 新檔案路徑)]。整份文件的註記搬到新路徑（UUID、留言、定位資料不變）。
        新路徑已有註記時合併。回傳搬了幾則。搬之前自動備份。"""
        moves = [(k, p) for k, p in moves if p]
        if not moves:
            return 0
        self.backup("搬移前")
        count = 0

        def mutate():
            nonlocal count
            count = 0
            docs = self._data["documents"]
            for old_key, new_path in moves:
                entry = docs.get(old_key)
                if not entry:
                    continue
                new_key = normalize_path(new_path)
                if new_key == old_key:
                    for a in entry["annotations"]:
                        a["doc_path"] = new_path
                    continue
                docs.pop(old_key)
                for a in entry["annotations"]:
                    a["doc_key"], a["doc_path"] = new_key, new_path
                    count += 1
                target = docs.get(new_key)
                if target is None:
                    docs[new_key] = entry
                else:
                    target["annotations"].extend(entry["annotations"])
                    if not target.get("encoding"):
                        target["encoding"] = entry.get("encoding")
        self._commit(mutate)
        return count
