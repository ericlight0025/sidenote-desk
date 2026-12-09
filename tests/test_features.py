"""進階功能：模糊搜尋、類別、標籤管理、備份還原、搬移重新連結、匯出、建議位置、設定、深色模式與新視窗。"""
import json
import os
import shutil
import time
import unittest

from tests.helpers import TempDirCase, write_bytes
from samples.fakedocs import build_xlsx, TXT_SOURCE
from doc_annotator import extras
from doc_annotator.anchoring import TextSelection, CellSelection
from doc_annotator.store import AnnotationStore, StoreError, load_settings, save_settings

def _read(path, mode="r"):
    with open(path, mode, **({} if "b" in mode else {"encoding": "utf-8"})) as fh:
        return fh.read()


try:
    import tkinter as tk
    _root = tk.Tk()
    _root.destroy()
    HAVE_TK = True
except Exception:
    HAVE_TK = False


class FuzzySearchTests(unittest.TestCase):
    HAY = "退貨單是否要排除？\nselect * from orders\n待確認\n退款報表.sql".casefold()

    def test_exact_and_multi_terms(self):
        self.assertEqual(extras.fuzzy_score("退貨", self.HAY), 1.0)
        self.assertEqual(extras.fuzzy_score("退款 報表", self.HAY), 1.0)
        self.assertEqual(extras.fuzzy_score("退款 不存在", self.HAY), 0.0)   # 每個關鍵字都要符合
        self.assertEqual(extras.fuzzy_score("", self.HAY), 1.0)

    def test_typo_tolerance(self):
        self.assertGreater(extras.fuzzy_score("ordrs", self.HAY), 0.7)       # 少一個字
        self.assertGreater(extras.fuzzy_score("selcet", self.HAY), 0.6)      # 打錯順序
        self.assertGreater(extras.fuzzy_score("退款單", self.HAY), 0.6)       # 錯一個字（退貨單）
        self.assertEqual(extras.fuzzy_score("xyzzy", self.HAY), 0.0)

    def test_short_terms_must_be_exact(self):
        self.assertEqual(extras.fuzzy_score("確定", self.HAY), 0.0)           # 兩個字不容錯，避免太雜

    def test_category(self):
        self.assertEqual(extras.category_of(r"D:\a\B.DOCX"), "Word")
        self.assertEqual(extras.category_of("x.xlsx"), "Excel")
        self.assertEqual(extras.category_of("x.java"), "Java")
        self.assertEqual(extras.category_of("x.sql"), "SQL")
        self.assertEqual(extras.category_of("x.txt"), "TXT")

    def test_10000_rows_fast(self):
        class A:
            def __init__(self, i):
                self.comment = f"第 {i} 則 退款金額的處理方式需要再確認 SELECT o.status FROM orders"
                self.original_excerpt = "o.status = 'PAID'"
                self.tags = ["待確認"]
                self.doc_path = f"D:/x/{i}.sql" if i % 2 else f"D:/x/{i}.java"
                self.doc_key = self.doc_path
        rows = [(A(i),) for i in range(10000)]
        t = time.perf_counter()
        out = extras.filter_rows(rows, "退款金額處理方試 ordrs", ["SQL"])
        self.assertLess(time.perf_counter() - t, 3.0)
        self.assertEqual(len(out), 5000)


class StoreV5Tests(TempDirCase):
    def setUp(self):
        super().setUp()
        self.svc = self.new_service()
        self.p = self.path("a.sql")
        write_bytes(self.p, "-- x\nSELECT 1;\nWHERE status = 'PAID'\n".encode())
        self.svc.open(self.p)

    def add(self, needle, comment, tags=()):
        t = self.svc.loaded.doc.text
        i = t.index(needle)
        anchor, ex = self.svc.preview(TextSelection(i, i + len(needle)))
        return self.svc.add(anchor, ex, comment, list(tags))

    def test_rename_merge_and_color(self):
        self.add("status", "a", ["待確定"])
        self.add("SELECT", "b", ["待確認", "待確定"])
        st = self.svc.store
        st.set_tag_color("待確定", "#ff3b30")
        self.assertEqual(st.rename_tag("待確定", "待確認"), 2)          # 已存在 = 合併
        self.assertEqual(st.tag_counts(), {"待確認": 2})
        self.assertEqual([a.tags for a in st.all_annotations()], [["待確認"], ["待確認"]])
        self.assertIsNone(st.tag_color("待確定"))
        st.set_tag_color("待確認", "#34c759")
        st.rename_tag("待確認", "Review")
        self.assertEqual(st.tag_color("review"), "#34c759")             # 顏色跟著改名
        with self.assertRaises(ValueError):
            st.set_tag_color("Review", "red; rm -rf")
        reread = self.new_service().store
        self.assertEqual(reread.tag_counts(), {"Review": 2})

    def test_backup_dedupe_prune_restore(self):
        st = self.svc.store
        st.backup_keep = 3
        self.add("status", "一")
        first = st.backup("手動")
        self.assertEqual(st.backup("手動"), first)                       # 內容沒變不重複存
        for i in range(5):
            self.add("SELECT", f"x{i}")
            st.backup("手動")
            time.sleep(0.01)
        items = st.list_backups()
        self.assertEqual(len(items), 3)                                   # 只留最近 3 份
        self.assertEqual(items[-1]["notes"], 4)
        st.restore(items[-1]["path"])
        self.assertEqual(len(self.new_service().store.all_annotations()), 4)
        self.assertTrue(any(b["reason"] == "還原前" for b in st.list_backups()))

    def test_delete_makes_backup_and_restore_rescues_corrupt_store(self):
        a = self.add("status", "要救回來的")
        self.svc.delete(a.id)
        self.assertEqual(self.svc.store.all_annotations(), [])
        before = [b for b in self.svc.store.list_backups() if b["reason"] == "刪除前"][0]
        with open(self.svc.store.path, "w", encoding="utf-8") as fh:
            fh.write("{壞掉")
        st = AnnotationStore(self.data)
        with self.assertRaises(StoreError):
            st.load()
        self.assertFalse(st.writable)
        st.restore(before["path"])                                        # 唯讀保護時也能還原
        self.assertTrue(st.writable)
        self.assertEqual([a.comment for a in self.new_service().store.all_annotations()], ["要救回來的"])

    def test_restore_rejects_bad_backup(self):
        bad = os.path.join(self.tmp, "bad.json")
        write_bytes(bad, b'{"documents": 3}')
        self.add("status", "原本的")
        with self.assertRaises(StoreError):
            self.svc.store.restore(bad)
        self.assertEqual(len(self.new_service().store.all_annotations()), 1)

    def test_relink_folder_move(self):
        self.add("status", "一")
        java = self.path(os.path.join("sub", "B.java"))
        os.makedirs(os.path.dirname(java))
        write_bytes(java, b"class B {}\n")
        self.svc.open(java)
        t = self.svc.loaded.doc.text
        self.svc.add(*self.svc.preview(TextSelection(0, 5)), "二", [])
        new_root = os.path.join(self.tmp, "moved")
        shutil.move(self.docs, new_root)
        os.makedirs(os.path.join(new_root, "elsewhere"))
        shutil.move(os.path.join(new_root, "a.sql"), os.path.join(new_root, "elsewhere", "a.sql"))
        st = self.svc.store
        plan = {os.path.basename(p["old"]): p for p in st.plan_relink(self.docs, new_root)}
        self.assertEqual(plan["B.java"]["how"], "相同相對路徑")
        self.assertEqual(plan["a.sql"]["how"], "同檔名")
        n = st.relink([(p["key"], p["new"]) for p in plan.values()])
        self.assertEqual(n, 2)
        svc = self.new_service()
        self.assertTrue(all(d["exists"] for d in svc.store.documents()))
        svc.open(os.path.join(new_root, "sub", "B.java"))
        self.assertEqual([v.resolution.state for v in svc.views()], ["ok"])   # 定位資料不變，仍然準確
        self.assertTrue(any(b["reason"] == "搬移前" for b in svc.store.list_backups()))

    def test_relink_ambiguous_name_not_guessed(self):
        self.add("status", "一")
        new_root = os.path.join(self.tmp, "moved")
        for d in ("x", "y"):
            os.makedirs(os.path.join(new_root, d))
            shutil.copy(self.p, os.path.join(new_root, d, "a.sql"))
        os.remove(self.p)
        plan = self.svc.store.plan_relink(self.docs, new_root)
        self.assertIsNone(plan[0]["new"])
        self.assertIn("同名檔", plan[0]["how"])

    def test_relink_merges_into_existing_doc(self):
        self.add("status", "舊路徑的")
        new = self.path("b.sql")
        shutil.copy(self.p, new)
        self.svc.open(new)
        self.add("SELECT", "新路徑的")
        os.remove(self.p)
        st = self.svc.store
        key = [d for d in st.documents() if not d["exists"]][0]["key"]
        st.relink([(key, new)])
        self.assertEqual(sorted(a.comment for a in st.list(self.svc.doc_key)), ["新路徑的", "舊路徑的"])

    def test_export_csv_and_html(self):
        self.add("status", "=HYPERLINK(\"http://x\")", ["<b>"])
        views = [v for v, _ in self.svc.all_views()]
        csv_path = os.path.join(self.tmp, "x.csv")
        self.assertEqual(extras.export_csv(csv_path, views), 1)
        raw = _read(csv_path, "rb")
        self.assertTrue(raw.startswith(b"\xef\xbb\xbf"))                  # BOM：Excel 不亂碼
        text = raw.decode("utf-8-sig")
        self.assertIn("'=HYPERLINK", text)                                 # 防公式注入
        html_path = os.path.join(self.tmp, "x.html")
        extras.export_html(html_path, views, include_path=False)
        h = _read(html_path)
        self.assertIn("&lt;b&gt;", h)
        self.assertNotIn("<b>", h)
        self.assertNotIn(self.p, h)
        self.assertIn("=HYPERLINK", h)

    def test_suggest_after_rewrite(self):
        a = self.add("status", "一")
        write_bytes(self.p, "-- x\nSELECT 1;\nWHERE stat = 'PAID'\n".encode())
        orphans = self.svc.orphan_views()
        self.assertEqual(len(orphans), 1)
        s = self.svc.suggest_for(a)
        loaded = self.svc.load_for(a)
        self.assertEqual(loaded.doc.text[s.selection.start:s.selection.end], "stat")
        self.assertEqual(s.label, "第 3 行")
        self.svc.rebind_to(a, s.selection)
        self.assertEqual(self.svc.orphan_views(), [])

    def test_suggest_by_similar_line(self):
        write_bytes(self.p, "aaa\nbbb\n退款單要排除已作廢的\nccc\n".encode())
        self.svc.open(self.p)
        a = self.add("退款單要排除已作廢的", "一")
        write_bytes(self.p, "zzz\n退款單需排除已經作廢的\nyyy\n".encode())
        s = self.svc.suggest_for(a)
        self.assertEqual(s.label, "第 2 行")
        self.assertGreater(s.score, 0.6)

    def test_suggest_cells(self):
        x = self.path("t.xlsx")
        build_xlsx(x, [("明細", [["品名", "金額"], ["蘋果", "100"], ["香蕉", "200"]])])
        self.svc.open(x)
        anchor, ex = self.svc.preview(CellSelection("明細", 2, 1, 2, 1))
        a = self.svc.add(anchor, ex, "蘋果價格", [])
        build_xlsx(x, [("明細", [["品名", "金額"], ["香蕉", "200"], ["青蘋果", "100"]])])
        s = self.svc.suggest_for(a)
        self.assertEqual((s.selection.r1, s.selection.c1), (3, 1))

    def test_settings_roundtrip_and_garbage(self):
        self.assertEqual(load_settings(self.data)["theme"], "light")
        save_settings({"theme": "dark", "backup_keep": 7}, self.data)
        self.assertEqual(load_settings(self.data)["theme"], "dark")
        self.assertEqual(load_settings(self.data)["backup_keep"], 7)
        write_bytes(os.path.join(self.data, "settings.json"), b'{"theme": "neon", "backup_keep": -1}')
        s = load_settings(self.data)
        self.assertEqual((s["theme"], s["backup_keep"]), ("light", 20))


@unittest.skipUnless(HAVE_TK, "需要 tkinter 與圖形顯示環境")
class GuiV5Tests(TempDirCase):
    def setUp(self):
        super().setUp()
        import gc
        gc.collect()
        from doc_annotator import gui
        self.gui = gui
        self.root = tk.Tk()
        self.app = gui.build_app(self.data, root=self.root)
        self.pump()

    def tearDown(self):
        try:
            if self.app.popup:
                self.app.popup.cancel(ask=False)
            self.pump()
            self.root.destroy()
        except tk.TclError:
            pass
        from doc_annotator.ui import set_theme
        set_theme("light")
        super().tearDown()

    def pump(self, n=5):
        for _ in range(n):
            self.root.update()

    def open_txt(self):
        p = self.path("n.txt")
        write_bytes(p, TXT_SOURCE.encode("utf-8"))
        self.assertTrue(self.app.open_path(p))
        self.pump()
        return p

    def note(self, needle, comment, tags=()):
        t = self.app.service.loaded.doc.text
        i = t.index(needle)
        self.app.viewer.set_selection(TextSelection(i, i + len(needle)))
        popup = self.app.add_note()
        popup.comment.insert("1.0", comment)
        for tg in tags:
            popup.tag_editor.add(tg)
        self.assertTrue(popup.save())
        self.pump()

    def test_dark_mode_toggle_keeps_doc_and_is_remembered(self):
        p = self.open_txt()
        self.note("決議一", "一")
        self.assertTrue(self.app.apply_theme("dark"))
        self.pump()
        from doc_annotator.ui import T
        self.assertEqual(T["name"], "dark")
        self.assertEqual(self.app.viewer.text.cget("background"), T["group"])
        self.assertEqual(self.app.service.doc_path, p)
        self.assertEqual(len(self.app.service.views()), 1)
        self.assertEqual(load_settings(self.data)["theme"], "dark")

    def test_card_search_segment_and_f3(self):
        self.open_txt()
        self.note("決議一", "退款要排除")
        self.note("決議二", "金額排序")
        self.app.card_search.set("退款", fire=True)
        self.pump()
        self.assertEqual([v.annotation.comment for v in self.app._shown], ["退款要排除"])
        self.app.card_search.set("", fire=True)
        ids = [v.annotation.id for v in self.app.service.views()]
        self.app.toggle_resolved(ids[0], True)
        self.app.card_filter.set("open")
        self.app.refresh_cards()
        self.assertEqual([v.annotation.comment for v in self.app._shown], ["金額排序"])
        self.app.card_filter.set("all")
        self.app.refresh_cards()
        self.app.selected_card = None
        self.app.next_card(1)
        first = self.app.selected_card
        self.app.next_card(1)
        self.assertNotEqual(self.app.selected_card, first)
        r = self.app.viewer.text.tag_ranges("focus")
        self.assertTrue(r)

    def test_all_notes_fuzzy_and_category(self):
        self.open_txt()
        self.note("決議一", "退款單要不要排除")
        sql = self.path("q.sql")
        write_bytes(sql, "SELECT status FROM orders;\n".encode())
        self.app.open_path(sql)
        self.note("status", "退款狀態")
        win = self.app.show_all_notes()
        self.pump()
        self.assertEqual(len(win.tree.get_children()), 2)
        win.search.set("退款單要排出", fire=True)                          # 錯字也找得到
        self.pump()
        self.assertEqual(len(win.tree.get_children()), 1)
        row = win.tree.item(win.tree.get_children()[0], "values")
        self.assertTrue(row[5].endswith("%"))
        win.search.set("", fire=True)
        win._toggle_cat("SQL")
        self.assertEqual([win.rows[i][0].comment for i in win.tree.get_children()], ["退款狀態"])

    def test_export_dialog(self):
        self.open_txt()
        self.note("決議一", "一")
        win = self.app.show_all_notes()
        from doc_annotator.windows import ExportDialog
        d = ExportDialog(win, win.visible_views())
        d.fmt.set("html")
        out = os.path.join(self.tmp, "r.html")
        self.assertEqual(d.export_to(out), 1)
        self.assertIn("一", _read(out))
        d.destroy()

    def test_orphan_window_binds_suggestion(self):
        p = self.open_txt()
        self.note("決議一", "一")
        text = _read(p).replace("決議一", "決議壹")
        write_bytes(p, text.encode("utf-8"))
        w = self.app.show_orphans()
        self.pump()
        self.assertEqual(len(w.tree.get_children()), 1)
        self.assertIsNotNone(w.suggestion)
        self.assertTrue(w.bind_suggestion())
        self.pump()
        self.assertEqual(len(w.tree.get_children()), 0)
        self.app.reload()
        self.assertEqual([v.resolution.state for v in self.app.service.views()], ["ok"])

    def test_relink_window(self):
        p = self.open_txt()
        self.note("決議一", "一")
        new_dir = os.path.join(self.tmp, "new")
        os.makedirs(new_dir)
        shutil.move(p, os.path.join(new_dir, "n.txt"))
        w = self.app.show_relink(p)
        self.pump()
        self.assertEqual(w.old_var.get(), self.docs)
        w.new_var.set(new_dir)
        w.preview()
        self.assertEqual(len(w.plan), 1)
        from unittest import mock
        with mock.patch("tkinter.messagebox.showinfo"):
            w.apply()
        self.assertEqual(len(w.missing.get_children()), 0)
        self.assertTrue(all(d["exists"] for d in self.app.service.store.documents()))

    def test_tag_manager_and_backup_window(self):
        self.open_txt()
        self.note("決議一", "一", ["待確定"])
        tm = self.app.show_tags()
        tm.set_color("待確定", "#ff3b30")
        self.assertTrue(tm._do_rename("待確定", "待確認"))
        self.assertEqual(self.app.service.store.tag_counts(), {"待確認": 1})
        bw = self.app.show_backups()
        self.pump()
        self.assertGreaterEqual(len(bw.tree.get_children()), 1)
        first = [i for i, b in bw._items.items() if b["reason"] == "改標籤前"][0]
        bw.tree.selection_set(first)
        from unittest import mock
        with mock.patch("tkinter.messagebox.askyesno", return_value=True), \
                mock.patch("tkinter.messagebox.showinfo"):
            bw.restore()
        self.assertEqual(self.app.service.store.tag_counts(), {"待確定": 1})

    def test_shortcuts_window_and_more_menu_items(self):
        w = self.app.show_shortcuts()
        self.pump()
        self.assertTrue(w.winfo_exists())


if __name__ == "__main__":
    unittest.main()
