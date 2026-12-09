import json
import os
from unittest import mock

from tests.helpers import TempDirCase
from doc_annotator.store import AnnotationStore, Annotation, StoreError, STATUS_RESOLVED, default_data_dir, ENV_DATA_DIR


def _read(path):
    with open(path, "rb") as fh:
        return fh.read()


def _ann(key="k", comment="留言"):
    return Annotation.new(key, "/x", comment, "摘錄", {"type": "text", "start": 0, "end": 1, "exact": "a"})


class StoreTests(TempDirCase):
    def test_roundtrip_and_no_temp_left(self):
        s = AnnotationStore(self.data); s.load()
        a = _ann(); s.add(a)
        s2 = AnnotationStore(self.data); s2.load()
        self.assertEqual(s2.get("k", a.id).comment, "留言")
        self.assertEqual([f for f in os.listdir(self.data) if f.endswith(".tmp")], [])

    def test_corrupt_json_is_never_overwritten(self):
        os.makedirs(self.data)
        path = os.path.join(self.data, "annotations.json")
        with open(path, "w", encoding="utf-8") as fh:
            fh.write('{"version": 1, "documents": {壞掉')
        before = _read(path)
        s = AnnotationStore(self.data)
        with self.assertRaises(StoreError):
            s.load()
        self.assertFalse(s.writable)
        with self.assertRaises(StoreError):
            s.add(_ann())
        self.assertEqual(_read(path), before)

    def test_wrong_shape_json_is_rejected(self):
        os.makedirs(self.data)
        path = os.path.join(self.data, "annotations.json")
        with open(path, "w", encoding="utf-8") as fh:
            json.dump([1, 2, 3], fh)
        s = AnnotationStore(self.data)
        with self.assertRaises(StoreError):
            s.load()
        with self.assertRaises(StoreError):
            s.save()

    def test_failed_replace_keeps_existing_file_and_memory(self):
        s = AnnotationStore(self.data); s.load()
        first = _ann("k", "第一則"); s.add(first)
        path = s.path
        before = _read(path)
        with mock.patch("doc_annotator.store.os.replace", side_effect=OSError("磁碟已滿")):
            with self.assertRaises(StoreError):
                s.add(_ann("k", "第二則"))
        self.assertEqual(_read(path), before)
        self.assertEqual(len(s.list("k")), 1)  # 記憶體也回復
        self.assertEqual([f for f in os.listdir(self.data) if f.endswith(".tmp")], [])

    def test_edit_comment_keeps_binding_and_rebind_keeps_original(self):
        s = AnnotationStore(self.data); s.load()
        a = _ann(); s.add(a)
        s.update_comment("k", a.id, "改過的留言")
        b = s.get("k", a.id)
        self.assertEqual(b.anchor, a.anchor)
        self.assertEqual(b.comment, "改過的留言")
        s.set_status("k", a.id, STATUS_RESOLVED)
        s.rebind("k", a.id, {"type": "text", "start": 5, "end": 6, "exact": "b"})
        c = s.get("k", a.id)
        self.assertEqual(c.id, a.id)
        self.assertEqual(c.original_excerpt, "摘錄")
        self.assertEqual(c.original_anchor, a.anchor)
        self.assertEqual(c.anchor["exact"], "b")
        self.assertEqual(c.status, STATUS_RESOLVED)  # 解決狀態與定位分開
        self.assertEqual(len(c.rebind_history), 1)

    def test_default_dir_uses_localappdata_or_env(self):
        with mock.patch.dict(os.environ, {"LOCALAPPDATA": r"C:\Users\x\AppData\Local"}, clear=False):
            os.environ.pop(ENV_DATA_DIR, None)
            self.assertTrue(default_data_dir().endswith("DocSideNotes"))
            self.assertIn("AppData", default_data_dir())
        with mock.patch.dict(os.environ, {ENV_DATA_DIR: self.data}):
            self.assertEqual(default_data_dir(), self.data)
