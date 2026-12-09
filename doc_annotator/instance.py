"""單一視窗：本工具已開著時，新的啟動請求改由既有視窗處理。

做法是本機資料夾當「信箱」，不使用網路或通訊埠：
- 執行中的視窗每秒更新 instance.json 的時間，並每 0.4 秒檢查 inbox/ 有沒有新請求。
- 新啟動的程式若看到 instance.json 很新，就把請求寫成 inbox/*.json，等既有視窗取走後自行結束；
  等不到（例如既有視窗當掉）就自己開一個新視窗。
"""
from __future__ import annotations

import json
import os
import time
import uuid

INSTANCE_FILE = "instance.json"
INBOX_DIR = "inbox"
HEARTBEAT_FRESH = 3.0   # 秒：instance.json 在這段時間內更新過，視為有視窗執行中
HANDOFF_WAIT = 2.5      # 秒：等既有視窗取走請求的時間
MAX_REQUEST_BYTES = 64 * 1024
MAX_SELECT_CHARS = 10_000
MAX_REQUESTS_PER_POLL = 5


def validate_request(req) -> dict | None:
    """信箱裡的請求只接受預期的欄位與型別；其他一律丟棄。請求只會「開檔＋選取」，不會執行任何東西。"""
    if not isinstance(req, dict):
        return None
    path, line, select = req.get("path"), req.get("line"), req.get("select")
    if path is not None and (not isinstance(path, str) or len(path) > 4096 or "\x00" in path):
        return None
    if line is not None and (not isinstance(line, int) or isinstance(line, bool) or not 0 <= line <= 10_000_000):
        line = None
    if select is not None and (not isinstance(select, str) or len(select) > MAX_SELECT_CHARS):
        select = None
    return {"path": path, "line": line, "select": select}


def _paths(data_dir: str) -> tuple[str, str]:
    return os.path.join(data_dir, INSTANCE_FILE), os.path.join(data_dir, INBOX_DIR)


def _write_json_atomic(path: str, payload: dict) -> None:
    tmp = f"{path}.{uuid.uuid4().hex}.tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(payload, fh, ensure_ascii=False)
    os.replace(tmp, path)


def running_instance_alive(data_dir: str) -> bool:
    inst, _ = _paths(data_dir)
    try:
        return time.time() - os.path.getmtime(inst) < HEARTBEAT_FRESH
    except OSError:
        return False


def send_request(data_dir: str, request: dict, wait: float = HANDOFF_WAIT) -> bool:
    """把開檔請求交給執行中的視窗。回傳 True 表示已被取走。"""
    if not running_instance_alive(data_dir):
        return False
    _, inbox = _paths(data_dir)
    try:
        os.makedirs(inbox, exist_ok=True)
        path = os.path.join(inbox, f"{time.time():.6f}-{uuid.uuid4().hex}.json")
        _write_json_atomic(path, request)
    except OSError:
        return False
    deadline = time.monotonic() + wait
    while time.monotonic() < deadline:
        if not os.path.exists(path):
            return True
        time.sleep(0.1)
    try:  # 沒人取走：收回請求，由自己開新視窗
        os.unlink(path)
        return False
    except FileNotFoundError:
        return True  # 剛好在最後一刻被取走
    except OSError:
        return False


class InstanceHost:
    """執行中的視窗這一端：心跳 + 收信。"""

    def __init__(self, data_dir: str):
        self.data_dir = data_dir
        self.inst, self.inbox = _paths(data_dir)

    def heartbeat(self) -> None:
        try:
            os.makedirs(self.data_dir, exist_ok=True)
            _write_json_atomic(self.inst, {"pid": os.getpid(), "time": time.time()})
        except OSError:
            pass

    def take_requests(self) -> list[dict]:
        out = []
        try:
            names = sorted(n for n in os.listdir(self.inbox) if n.endswith(".json"))
        except OSError:
            return out
        for name in names[:MAX_REQUESTS_PER_POLL]:
            path = os.path.join(self.inbox, name)
            try:
                if os.path.getsize(path) > MAX_REQUEST_BYTES:
                    os.unlink(path)  # 異常大小的請求直接丟棄
                    continue
                with open(path, "r", encoding="utf-8") as fh:
                    req = json.load(fh)
                os.unlink(path)
            except (OSError, ValueError):
                try:
                    os.unlink(path)  # 壞掉的請求不要一直留在信箱裡
                except OSError:
                    pass
                continue
            clean = validate_request(req)
            if clean is not None:
                out.append(clean)
        return out

    def close(self) -> None:
        try:
            with open(self.inst, "r", encoding="utf-8") as fh:
                if json.load(fh).get("pid") != os.getpid():
                    return
            os.unlink(self.inst)
        except (OSError, ValueError):
            pass
