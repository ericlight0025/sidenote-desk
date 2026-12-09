"""標籤與全部註記查詢。"""
import os

from tests.helpers import TempDirCase, write_bytes
from doc_annotator.anchoring import TextSelection
from doc_annotator.store import normalize_tags, DEFAULT_PRESET_TAGS, STATUS_RESOLVED
from samples.fakedocs import TXT_SOURCE, SQL_SOURCE


class NormalizeTagsTests(TempDirCase):
    def test_trim_dedupe_commas_case(self):
        self.assertEqual(normalize_tags(["  待確認 ", "bug", "BUG", "a,b", "", "x\ny"], known=["Bug"]),
                         ["待確認", "Bug", "a b", "x y"])


class TagQueryTests(TempDirCase):
    def setUp(self):
        super().setUp()
        self.txt = self.path("n.txt"); write_bytes(self.txt, TXT_SOURCE.encode())
        self.sql = self.path("q.sql"); write_bytes(self.sql, SQL_SOURCE.encode())
        svc = self.new_service()
        self.ids = {}
        for path, needle, tags in ((self.txt, "決議一", ["待確認", "財務"]),
                                   (self.txt, "決議二", ["財務"]),
                                   (self.sql, "ORDER BY", ["Bug"])):
            svc.open(path)
            i = svc.loaded.doc.text.index(needle)
            a, ex = svc.preview(TextSelection(i, i + len(needle)))
            self.ids[needle] = svc.add(a, ex, f"留言 {needle}", tags).id

    def comments(self, entries):
        return sorted(a.comment for a, _ in entries)

    def test_tags_saved_and_reloaded(self):
        svc = self.new_service(); svc.open(self.txt)
        self.assertEqual(svc.view(self.ids["決議一"]).annotation.tags, ["待確認", "財務"])

    def test_filter_all_any_across_files(self):
        svc = self.new_service()
        self.assertEqual(len(svc.all_entries()), 3)
        self.assertEqual(self.comments(svc.all_entries(["財務"])), ["留言 決議一", "留言 決議二"])
        self.assertEqual(self.comments(svc.all_entries(["財務", "待確認"], "all")), ["留言 決議一"])
        self.assertEqual(self.comments(svc.all_entries(["待確認", "bug"], "any")),
                         ["留言 ORDER BY", "留言 決議一"])  # 不分大小寫

    def test_resolved_hidden_when_requested(self):
        svc = self.new_service(); svc.open(self.txt)
        svc.set_resolved(self.ids["決議二"], True)
        self.assertEqual(self.comments(svc.all_entries(["財務"], include_resolved=False)), ["留言 決議一"])
        self.assertEqual(len(svc.all_entries(["財務"])), 2)

    def test_edit_tags_keeps_binding(self):
        svc = self.new_service(); svc.open(self.txt)
        before = svc.view(self.ids["決議一"]).annotation
        svc.edit_comment(self.ids["決議一"], "改過", ["TODO", "todo", "財務"])
        after = self.new_service(); after.open(self.txt)
        a = after.view(self.ids["決議一"]).annotation
        self.assertEqual(a.anchor, before.anchor)
        self.assertEqual(a.tags, ["TODO", "財務"])  # 沿用預設標籤的寫法、去重

    def test_missing_file_flagged(self):
        os.remove(self.sql)
        svc = self.new_service()
        flags = {a.comment: exists for a, exists in svc.all_entries()}
        self.assertFalse(flags["留言 ORDER BY"])
        self.assertTrue(flags["留言 決議一"])

    def test_known_tags_by_usage_then_presets(self):
        svc = self.new_service()
        known = svc.known_tags()
        self.assertEqual(known[0], "財務")  # 用最多次
        for t in DEFAULT_PRESET_TAGS:
            self.assertIn(t, known)

    def test_old_json_without_tags_still_loads(self):
        import json
        path = os.path.join(self.data, "annotations.json")
        with open(path, encoding="utf-8") as fh:
            data = json.load(fh)
        for entry in data["documents"].values():
            for a in entry["annotations"]:
                a.pop("tags", None)
        with open(path, "w", encoding="utf-8") as fh:
            json.dump(data, fh, ensure_ascii=False)
        svc = self.new_service()
        self.assertTrue(all(a.tags == [] for a, _ in svc.all_entries()))
