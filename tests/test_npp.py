"""Notepad++ 串接：外部選取文字的定位、單一視窗信箱、多視窗同時寫入。"""
import gc
import os
import threading
import time

from tests.helpers import TempDirCase, write_bytes
from doc_annotator.anchoring import find_text_near_line
from doc_annotator.readers import parse_text
from doc_annotator.store import AnnotationStore, Annotation
from doc_annotator import instance
import npp_command


class FindNearLineTests(TempDirCase):
    def doc(self, text):
        return parse_text(text.encode("utf-8"))

    def test_picks_occurrence_nearest_line(self):
        d = self.doc("return null;\nx\nreturn null;\ny\nreturn null;\n")
        for line, expect_line in ((1, 1), (3, 3), (5, 5), (2, 3), (6, 5)):
            s = find_text_near_line(d, "return null;", line)
            self.assertEqual(d.text.count("\n", 0, s.start) + 1, expect_line, line)

    def test_zero_based_line_tolerated(self):
        d = self.doc("a\nTARGET\nb\n" + "c\n" * 20 + "TARGET\n")
        s = find_text_near_line(d, "TARGET", 1)  # 0 起算的第 1 行 = 實際第 2 行
        self.assertEqual(d.text.count("\n", 0, s.start) + 1, 2)

    def test_multiline_crlf_selection(self):
        d = self.doc("SELECT *\nFROM t\nWHERE x = 1;\n")
        s = find_text_near_line(d, "FROM t\r\nWHERE x", 3)  # 游標在選取結尾那一行
        self.assertEqual(d.text[s.start:s.end], "FROM t\nWHERE x")

    def test_not_found_or_blank(self):
        d = self.doc("abc\n")
        self.assertIsNone(find_text_near_line(d, "未存檔的新字", 1))
        self.assertIsNone(find_text_near_line(d, "   ", 1))

    def test_no_line_requires_unique(self):
        d = self.doc("a b a\n")
        self.assertIsNone(find_text_near_line(d, "a", None))
        self.assertIsNotNone(find_text_near_line(d, "b", None))

    def test_trailing_whitespace_from_editor(self):
        d = self.doc("    int total = 0;\n")
        s = find_text_near_line(d, "int total = 0;\r\n", 1)
        self.assertEqual(d.text[s.start:s.end], "int total = 0;")


class _NoTkGcInThreads(TempDirCase):
    """先在主執行緒做一次垃圾回收：避免先前 GUI 測試留下的 Tk 物件在背景執行緒被回收而中止程式。"""

    def setUp(self):
        super().setUp()
        gc.collect()


class InstanceMailboxTests(_NoTkGcInThreads):
    def test_no_running_instance(self):
        self.assertFalse(instance.send_request(self.data, {"path": "x"}, wait=0.2))

    def test_handoff_to_running_instance(self):
        host = instance.InstanceHost(self.data)
        host.heartbeat()
        got = []

        def consumer():
            for _ in range(30):
                reqs = host.take_requests()
                if reqs:
                    got.extend(reqs)
                    return
                time.sleep(0.05)

        t = threading.Thread(target=consumer)
        t.start()
        ok = instance.send_request(self.data, {"path": "D:/a.sql", "line": 5, "select": "SELECT"}, wait=2)
        t.join()
        self.assertTrue(ok)
        self.assertEqual(got, [{"path": "D:/a.sql", "line": 5, "select": "SELECT"}])
        host.close()
        self.assertFalse(os.path.exists(os.path.join(self.data, "instance.json")))

    def test_stale_instance_not_trusted(self):
        host = instance.InstanceHost(self.data)
        host.heartbeat()
        old = time.time() - 60
        os.utime(os.path.join(self.data, "instance.json"), (old, old))
        self.assertFalse(instance.send_request(self.data, {"path": "x"}, wait=0.2))

    def test_unclaimed_request_is_withdrawn(self):
        instance.InstanceHost(self.data).heartbeat()  # 有心跳但沒人收信（例如視窗卡住）
        self.assertFalse(instance.send_request(self.data, {"path": "x"}, wait=0.3))
        self.assertEqual(os.listdir(os.path.join(self.data, "inbox")), [])


class MultiWindowStoreTests(_NoTkGcInThreads):
    def test_two_windows_do_not_overwrite_each_other(self):
        a = AnnotationStore(self.data); a.load()
        b = AnnotationStore(self.data); b.load()  # 兩個視窗各自載入（此時都是空的）
        ann = lambda c: Annotation.new("k", "/x", c, "e", {"type": "text"})
        a.add(ann("視窗 A"))
        b.add(ann("視窗 B"))  # B 寫入前會重讀，不會蓋掉 A
        c = AnnotationStore(self.data); c.load()
        self.assertEqual(sorted(x.comment for x in c.list("k")), ["視窗 A", "視窗 B"])

    def test_concurrent_writers(self):
        def writer(n):
            s = AnnotationStore(self.data); s.load()
            for i in range(10):
                s.add(Annotation.new("k", "/x", f"{n}-{i}", "e", {"type": "text"}))
        ts = [threading.Thread(target=writer, args=(n,)) for n in range(4)]
        for t in ts: t.start()
        for t in ts: t.join()
        s = AnnotationStore(self.data); s.load()
        self.assertEqual(len(s.list("k")), 40)
        self.assertFalse(os.path.exists(os.path.join(self.data, "annotations.lock")))

    def test_stale_lock_is_cleared(self):
        os.makedirs(self.data)
        lock = os.path.join(self.data, "annotations.lock")
        write_bytes(lock, b"999")
        old = time.time() - 120
        os.utime(lock, (old, old))
        s = AnnotationStore(self.data); s.load()
        s.add(Annotation.new("k", "/x", "ok", "e", {"type": "text"}))
        self.assertEqual(len(s.list("k")), 1)


class NppCommandTests(TempDirCase):
    def test_command_uses_pythonw_when_present(self):
        exe = self.path("python.exe"); write_bytes(exe, b"")
        write_bytes(self.path("pythonw.exe"), b"")
        cmd = npp_command.build_command(exe, r"D:\tools\run.py")
        self.assertIn("pythonw.exe", cmd)
        self.assertIn('"--select=$(CURRENT_WORD)"', cmd)
        self.assertIn('"$(FULL_CURRENT_PATH)"', cmd)
