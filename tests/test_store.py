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


class TwoWindowTests(TempDirCase):
    """兩個視窗開著同一則註記，記憶體各有一份；只能改這次動到的欄位，不能把整則舊資料寫回去。"""

    def setUp(self):
        super().setUp()
        self.a = AnnotationStore(self.data); self.a.load()
        self.ann = _ann(comment="原本的留言"); self.ann.tags = ["待確認"]; self.a.add(self.ann)
        self.b = AnnotationStore(self.data); self.b.load()

    def on_disk(self):
        s = AnnotationStore(self.data); s.load()
        return s.get("k", self.ann.id)

    def test_edits_to_different_fields_are_both_kept(self):
        new_anchor = {"type": "text", "start": 5, "end": 6, "exact": "b"}
        self.a.update_comment("k", self.ann.id, "視窗 A 改的留言")
        self.b.set_status("k", self.ann.id, STATUS_RESOLVED)
        self.a.rebind("k", self.ann.id, new_anchor)
        self.b.update_comment("k", self.ann.id, "視窗 A 改的留言", ["財務"])
        r = self.on_disk()
        self.assertEqual((r.comment, r.status, r.anchor, r.tags), ("視窗 A 改的留言", STATUS_RESOLVED, new_anchor, ["財務"]))

    def test_rebind_in_both_windows_keeps_every_old_position(self):
        first, second = ({"type": "text", "start": n, "end": n + 1, "exact": "b"} for n in (5, 9))
        self.a.rebind("k", self.ann.id, first)
        self.b.rebind("k", self.ann.id, second)
        r = self.on_disk()
        self.assertEqual(r.anchor, second)
        self.assertEqual([h["anchor"] for h in r.rebind_history], [self.ann.anchor, first])

    def test_editing_the_same_comment_is_refused_instead_of_overwritten(self):
        self.a.update_comment("k", self.ann.id, "A 先存")
        with self.assertRaisesRegex(StoreError, "另一個視窗"):
            self.b.update_comment("k", self.ann.id, "B 後存")
        self.assertEqual(self.on_disk().comment, "A 先存")
        # 被拒絕後，B 看到的是最新內容，重新編輯就能存，不會一直失敗
        self.assertEqual(self.b.get("k", self.ann.id).comment, "A 先存")
        self.b.update_comment("k", self.ann.id, "B 看過 A 的再改")
        self.assertEqual(self.on_disk().comment, "B 看過 A 的再改")

    def test_conflict_is_judged_by_what_the_user_saw_when_editing_started(self):
        seen = self.b.get("k", self.ann.id)      # B 打開編輯浮窗
        self.a.update_comment("k", self.ann.id, "A 先存")
        self.b.reload()                          # 浮窗開著時，B 的清單重讀了磁碟
        with self.assertRaisesRegex(StoreError, "另一個視窗"):
            self.b.update_comment("k", self.ann.id, "B 後存", seen=seen)
        self.assertEqual(self.on_disk().comment, "A 先存")

    def test_changing_only_tags_keeps_the_other_windows_comment(self):
        seen = self.b.get("k", self.ann.id)
        self.a.update_comment("k", self.ann.id, "A 改的留言")
        self.b.update_comment("k", self.ann.id, seen.comment, ["財務"], seen)
        self.assertEqual((self.on_disk().comment, self.on_disk().tags), ("A 改的留言", ["財務"]))

    def test_note_deleted_in_the_other_window_is_not_brought_back(self):
        self.a.delete("k", self.ann.id)
        for change in (lambda: self.b.update_comment("k", self.ann.id, "x"),
                       lambda: self.b.set_status("k", self.ann.id, STATUS_RESOLVED)):
            with self.assertRaises(StoreError):
                change()
        self.assertIsNone(self.on_disk())
        self.assertEqual(self.b.list("k"), [])   # B 的畫面也跟著更新

    def test_fields_written_by_a_newer_version_survive(self):
        with open(self.a.path, encoding="utf-8") as fh:
            data = json.load(fh)
        data["documents"]["k"]["annotations"][0]["新版欄位"] = 7
        with open(self.a.path, "w", encoding="utf-8") as fh:
            json.dump(data, fh)
        self.b.set_status("k", self.ann.id, STATUS_RESOLVED)
        with open(self.a.path, encoding="utf-8") as fh:
            self.assertEqual(json.load(fh)["documents"]["k"]["annotations"][0]["新版欄位"], 7)


class WrongStructureTests(TempDirCase):
    """合法的 JSON，但結構不對（例如手動改壞）：要進入唯讀保護，不能讓程式開不起來。"""

    def write(self, data):
        os.makedirs(self.data, exist_ok=True)
        path = os.path.join(self.data, "annotations.json")
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(data if isinstance(data, str) else json.dumps(data, ensure_ascii=False))
        return path

    def with_note(self, **changes):
        note = _ann().to_dict(); note.update(changes)
        return {"version": 1, "documents": {"k": {"annotations": [note]}}}

    def bad_files(self):
        docs = lambda value: {"version": 1, "documents": value}
        yield "文件資料是 null", docs({"k": None})
        yield "文件資料是清單", docs({"k": []})
        yield "annotations 是物件", docs({"k": {"annotations": {}}})
        yield "註記是字串", docs({"k": {"annotations": ["x"]}})
        yield "註記缺欄位", docs({"k": {"annotations": [{"id": "1"}]}})
        yield "留言是數字", self.with_note(comment=5)
        yield "標籤是字串", self.with_note(tags="財務")
        yield "標籤裡有 null", self.with_note(tags=["財務", None])
        yield "定位資料是清單", self.with_note(anchor=[])
        yield "改綁紀錄裡有字串", self.with_note(rebind_history=["x"])
        yield "標籤顏色是數字", {**docs({}), "tag_colors": {"財務": 1}}
        yield "巢狀過深", '{"version":1,"documents":{"k":' + "[" * 200000 + "]" * 200000 + "}}"

    def test_wrong_structure_enters_read_only_protection(self):
        for name, data in self.bad_files():
            with self.subTest(name):
                path = self.write(data)
                before = _read(path)
                s = AnnotationStore(self.data)
                with self.assertRaises(StoreError):
                    s.load()
                self.assertFalse(s.writable)
                self.assertEqual(_read(path), before)

    def test_missing_optional_fields_are_still_accepted(self):
        note = _ann().to_dict()
        for name in ("tags", "rebind_history", "doc_path"):
            del note[name]
        self.write({"documents": {"k": {"annotations": [note]}, "沒有註記": {"encoding": "cp950"}}})
        s = AnnotationStore(self.data); s.load()
        self.assertEqual(s.list("k")[0].tags, [])
        s.add(_ann("沒有註記"))
        s.rebind("k", note["id"], {"type": "text"})
        self.assertEqual(len(s.list("沒有註記")), 1)

    def test_backup_with_wrong_structure_is_listed_and_a_good_one_can_be_restored(self):
        s = AnnotationStore(self.data); s.load(); s.add(_ann(comment="要救回來的")); s.backup()
        good = s.list_backups()[0]["path"]
        for name, data in self.bad_files():
            with self.subTest(name):
                path = self.write(data)
                broken = AnnotationStore(self.data)
                with self.assertRaises(StoreError):
                    broken.load()
                bad_copy = os.path.join(s.backup_dir, "annotations-20200101-000000-000001-手動.json")
                os.replace(path, bad_copy)
                self.assertIsNone(broken.list_backups()[-1]["notes"])
                with self.assertRaises(StoreError):
                    broken.restore(bad_copy)
                broken.restore(good)
                self.assertTrue(broken.writable)
                self.assertEqual([a.comment for a in broken.list("k")], ["要救回來的"])
