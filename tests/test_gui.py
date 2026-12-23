"""Tkinter 畫面自動測試。沒有圖形環境（或沒有 tkinter）時自動略過。

在 Windows 上直接執行即可；Linux 需 X 顯示（例如 xvfb-run）。
"""
import os
import unittest
from unittest import mock

from doc_annotator.store import AnnotationStore
from tests.helpers import TempDirCase, sha256_file, write_bytes
from samples.fakedocs import build_xlsx, build_docx, XLSX_SHEETS, DOCX_BODY, TXT_SOURCE

try:
    import tkinter as tk
    _root = tk.Tk()
    _root.destroy()
    HAVE_TK = True
except Exception:  # 沒有 tkinter 或沒有顯示器
    HAVE_TK = False


@unittest.skipUnless(HAVE_TK, "需要 tkinter 與圖形顯示環境")
class GuiTests(TempDirCase):
    def setUp(self):
        super().setUp()
        from doc_annotator import gui
        self.gui = gui
        self.root = tk.Tk()
        self.root.withdraw()
        self.app = gui.build_app(self.data, root=self.root)
        self.root.deiconify()
        self.pump()

    def tearDown(self):
        try:
            if self.app.popup:
                self.app.popup.cancel(ask=False)
            self.pump()
            self.root.destroy()
        except tk.TclError:
            pass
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

    def select_text(self, needle):
        text = self.app.service.loaded.doc.text
        i = text.index(needle)
        from doc_annotator.anchoring import TextSelection
        sel = TextSelection(i, i + len(needle))
        self.app.viewer.set_selection(sel)
        return sel

    def test_popup_keeps_selection_and_focus_then_saves(self):
        p = self.open_txt()
        before = sha256_file(p)
        sel = self.select_text("登入頁面驗收")
        popup = self.app.add_note()
        self.assertIsNotNone(popup)
        self.pump(10)
        # 焦點在留言欄（有視窗管理員時）；選取範圍已被保存成 pending 標記，且原選取未消失
        focus = self.root.focus_get()
        if focus is not None:
            self.assertIs(focus, popup.comment)
        txt = self.app.viewer.text
        self.assertEqual(self.app.viewer.get_selection(), sel)
        ranges = txt.tag_ranges("pending")
        self.assertEqual(len(ranges), 2)
        self.assertEqual(txt.get(ranges[0], ranges[1]), "登入頁面驗收")
        popup.comment.insert("1.0", "請確認日期")
        self.assertTrue(popup.save())
        self.pump()
        self.assertIsNone(self.app.popup)
        views = self.app.service.views()
        self.assertEqual(len(views), 1)
        self.assertEqual(views[0].annotation.comment, "請確認日期")
        self.assertEqual(txt.tag_ranges("pending"), ())
        self.assertEqual(sha256_file(p), before)

    def test_cancel_does_not_create(self):
        self.open_txt()
        self.select_text("決議二")
        popup = self.app.add_note()
        self.pump()
        popup.cancel()
        self.pump()
        self.assertEqual(self.app.service.views(), [])
        # 有內容時取消要先確認；選「否」則浮窗保留
        self.select_text("決議二")
        popup = self.app.add_note()
        popup.comment.insert("1.0", "未存內容")
        with mock.patch.object(self.gui.messagebox, "askyesno", return_value=False) as ask:
            self.assertFalse(popup.cancel())
            ask.assert_called_once()
        self.assertIsNotNone(self.app.popup)
        with mock.patch.object(self.gui.messagebox, "askyesno", return_value=True):
            popup.comment.focus_force()  # 按鍵事件只送給有焦點的視窗；CI 的 Windows 桌面不會自動給焦點
            self.pump()
            popup.comment.event_generate("<Escape>")
            self.pump()
        self.assertIsNone(self.app.popup)
        self.assertEqual(self.app.service.views(), [])

    def test_reload_with_unsaved_comment_asks_first(self):
        self.open_txt()
        self.select_text("決議二")
        popup = self.app.add_note()
        popup.comment.insert("1.0", "先存起來")
        with mock.patch.object(self.gui.messagebox, "askyesnocancel", return_value=None):
            self.app.reload()  # 取消 → 不重新載入、浮窗仍在
        self.assertIsNotNone(self.app.popup)
        with mock.patch.object(self.gui.messagebox, "askyesnocancel", return_value=True):
            self.app.reload()  # 是 → 先儲存再重新載入
        self.pump()
        self.assertIsNone(self.app.popup)
        self.assertEqual([v.annotation.comment for v in self.app.service.views()], ["先存起來"])

    def test_edit_conflict_keeps_typed_text_then_shows_latest(self):
        self.open_txt()
        self.select_text("決議二")
        popup = self.app.add_note()
        popup.comment.insert("1.0", "原本的留言")
        popup.save()
        ann = self.app.service.views()[0].annotation
        popup = self.app.edit_note(ann.id)
        other = AnnotationStore(self.data); other.load()      # 另一個視窗
        other.update_comment(ann.doc_key, ann.id, "另一個視窗改的")
        self.app.service.store.reload()                       # 浮窗開著時，這邊的清單重讀了磁碟
        popup.comment.delete("1.0", "end")
        popup.comment.insert("1.0", "這邊打了很久的字")
        with mock.patch.object(self.gui.messagebox, "showerror") as err:
            self.assertFalse(popup.save())
        self.assertIn("另一個視窗", err.call_args[0][1])
        self.assertIs(self.app.popup, popup)
        self.assertEqual(popup.text_value, "這邊打了很久的字")
        popup.cancel(ask=False)
        self.pump()
        popup = self.app.edit_note(ann.id)
        self.assertEqual(popup.text_value, "另一個視窗改的")
        popup.comment.insert("end", "，補充")
        self.assertTrue(popup.save())
        self.assertEqual(self.app.service.views()[0].annotation.comment, "另一個視窗改的，補充")

    def test_popup_clamped_back_on_screen(self):
        self.open_txt()
        self.select_text("決議二")
        popup = self.app.add_note()
        self.pump()
        popup.geometry("+-3000+-3000")
        self.pump()
        popup.clamp_to_screen()
        self.pump()
        self.assertGreaterEqual(popup.winfo_x(), -popup.winfo_vrootx() - 1)
        self.assertGreaterEqual(popup.winfo_y(), -popup.winfo_vrooty() - 1)
        popup.cancel(ask=False)

    def test_xlsx_rect_and_cross_sheet_jump(self):
        from doc_annotator.anchoring import CellSelection
        p = self.path("x.xlsx")
        build_xlsx(p, XLSX_SHEETS)
        self.assertTrue(self.app.open_path(p))
        self.pump()
        grid = self.app.viewer
        grid.set_selection(CellSelection("庫存", 2, 2, 3, 3))
        popup = self.app.add_note()
        popup.comment.insert("1.0", "庫存矩形")
        self.assertTrue(popup.save())
        grid.switch_sheet("銷售")
        self.assertEqual(grid.sheet.name, "銷售")
        ann_id = self.app.service.views()[0].annotation.id
        self.assertTrue(self.app.jump_to(ann_id))
        self.assertEqual(grid.sheet.name, "庫存")  # 自動切到對應工作表
        self.assertEqual(grid.focus_sel, CellSelection("庫存", 2, 2, 3, 3))

    def test_grid_mouse_drag_selects_rectangle(self):
        p = self.path("x.xlsx")
        build_xlsx(p, XLSX_SHEETS)
        self.app.open_path(p)
        self.pump()
        grid = self.app.viewer
        cw, rh, hw, hh = grid.COL_W, grid.ROW_H, grid.HDR_W, grid.HDR_H
        cv = grid.canvas
        cv.event_generate("<ButtonPress-1>", x=hw + cw // 2, y=hh + rh + rh // 2)          # B2? → A2
        cv.event_generate("<B1-Motion>", x=hw + cw * 2 + cw // 2, y=hh + rh * 3 + rh // 2)  # C4
        self.pump()
        sel = grid.get_selection()
        self.assertEqual((sel.r1, sel.c1, sel.r2, sel.c2), (2, 1, 4, 3))

    def test_orphan_jump_does_not_highlight(self):
        p = self.open_txt()
        self.select_text("決議二")
        popup = self.app.add_note()
        popup.comment.insert("1.0", "x")
        popup.save()
        write_bytes(p, "內容全改\n".encode("utf-8"))
        self.app.reload()
        self.pump()
        ann_id = self.app.service.views()[0].annotation.id
        self.assertFalse(self.app.jump_to(ann_id))
        self.assertEqual(self.app.viewer.text.tag_ranges("focus"), ())

    def test_docx_open_and_error_file(self):
        p = self.path("w.docx")
        build_docx(p, DOCX_BODY)
        self.assertTrue(self.app.open_path(p))
        bad = self.path("old.doc")
        write_bytes(bad, b"\xd0\xcf\x11\xe0" + b"\x00" * 20)
        with mock.patch.object(self.gui.messagebox, "showerror") as err:
            self.assertFalse(self.app.open_path(bad))
            err.assert_called_once()

    def test_cp950_prompt(self):
        p = self.path("big5.txt")
        write_bytes(p, TXT_SOURCE.encode("cp950"))
        with mock.patch.object(self.gui.messagebox, "askyesno", return_value=False):
            self.assertFalse(self.app.open_path(p))  # 不選就不開，不顯示亂碼
        self.assertIsNone(self.app.viewer)
        with mock.patch.object(self.gui.messagebox, "askyesno", return_value=True):
            self.assertTrue(self.app.open_path(p))
        self.assertIn("決議一", self.app.viewer.text.get("1.0", "end"))

    # ---------------------------------------------------------------- Notepad++ 串接
    def test_external_request_selects_text_and_opens_popup(self):
        p = self.path("dup.sql")
        write_bytes(p, "SELECT 1;\nSELECT 2;\nSELECT 1;\n".encode("utf-8"))
        popup = self.app.handle_request(p, 3, "SELECT 1;")
        self.assertIsNotNone(popup)
        self.pump()
        txt = self.app.viewer.text
        r = txt.tag_ranges("pending")
        self.assertEqual(str(r[0]), "3.0")  # 第 3 行那一個，不是第 1 行
        popup.comment.insert("1.0", "來自 Notepad++")
        self.assertTrue(popup.save())
        self.assertEqual(self.app.service.views()[0].annotation.comment, "來自 Notepad++")

    def test_external_request_text_not_found(self):
        p = self.open_txt()
        with mock.patch.object(self.gui.messagebox, "showinfo") as info:
            self.assertIsNone(self.app.handle_request(p, 2, "還沒存檔的新句子"))
            info.assert_called_once()
        self.assertIsNone(self.app.popup)

    def test_mailbox_request_reaches_running_window(self):
        # 不用背景執行緒（Tk 物件只能在主執行緒操作），直接把請求放進信箱再讓視窗處理
        import json
        p = self.open_txt()
        self.app.start_instance_host()
        inbox = os.path.join(self.data, "inbox")
        os.makedirs(inbox, exist_ok=True)
        req = os.path.join(inbox, "1-test.json")
        with open(req, "w", encoding="utf-8") as fh:
            json.dump({"path": p, "line": 5, "select": "報表匯出"}, fh, ensure_ascii=False)
        for _ in range(40):
            self.root.update()
            if not os.path.exists(req) and self.app.popup:
                break
            self.root.after(50)
        self.assertFalse(os.path.exists(req))
        self.assertIsNotNone(self.app.popup)
        self.app.popup.cancel(ask=False)

    # ---------------------------------------------------------------- 標籤與全部註記
    def test_popup_tags_enter_autocomplete_and_save(self):
        self.open_txt()
        self.select_text("決議一")
        popup = self.app.add_note()
        self.pump()
        te = popup.tag_editor
        te.entry.focus_force()  # 鍵盤事件要送到有焦點的輸入框
        self.pump()
        te.entry.insert(0, "財務")
        te.entry.event_generate("<Return>")
        te.entry.insert(0, "待")                     # 自動完成：預設標籤「待確認」
        te.entry.event_generate("<KeyRelease>", keysym="a")
        self.pump()
        self.assertEqual(te.suggest.get(0), "待確認")
        te.entry.event_generate("<Return>")          # 選取建議
        te.entry.insert(0, "還沒按 Enter")            # 儲存時也要收進去
        self.assertTrue(popup.dirty)
        popup.comment.insert("1.0", "有標籤的留言")
        self.assertTrue(popup.save())
        ann = self.app.service.views()[0].annotation
        self.assertEqual(ann.tags, ["財務", "待確認", "還沒按 Enter"])

    def test_tag_escape_closes_suggestions_not_popup(self):
        self.open_txt()
        self.select_text("決議一")
        popup = self.app.add_note()
        self.pump()  # 先讓浮窗把焦點放到留言欄，再把焦點移到標籤欄
        te = popup.tag_editor
        te.entry.focus_force()
        self.pump()
        te.entry.insert(0, "T")
        te.entry.event_generate("<KeyRelease>", keysym="T")
        self.pump()
        self.assertTrue(te.suggest.winfo_ismapped())
        te.entry.focus_set()
        te.entry.event_generate("<Escape>")
        self.pump()
        self.assertFalse(te.suggest.winfo_ismapped())
        self.assertIsNotNone(self.app.popup)
        popup.cancel(ask=False)

    def test_all_notes_filter_and_open_and_jump(self):
        p = self.open_txt()
        for needle, tags in (("決議一", ["財務", "待確認"]), ("決議二", ["財務"])):
            self.select_text(needle)
            popup = self.app.add_note()
            popup.comment.insert("1.0", needle)
            for t in tags:
                popup.tag_editor.add(t)
            self.assertTrue(popup.save())
        sql = self.path("q.sql")
        write_bytes(sql, "SELECT 1;\n".encode("utf-8"))
        self.app.open_path(sql)                      # 先切到別的檔案
        win = self.app.show_all_notes(["財務", "待確認"])
        self.pump()
        self.assertEqual(len(win.tree.get_children()), 1)
        win.mode.set("any"); win.refresh()
        self.assertEqual(len(win.tree.get_children()), 2)
        win.set_filter([])
        first = [i for i in win.tree.get_children() if win.rows[i][0].comment == "決議一"][0]
        win.tree.selection_set(first)
        win.open_selected()                           # 開啟並定位：切回 n.txt 並高亮
        self.pump()
        self.assertEqual(self.app.service.doc_path, p)
        r = self.app.viewer.text.tag_ranges("focus")
        self.assertEqual(self.app.viewer.text.get(r[0], r[1]), "決議一")

    def test_card_tag_click_opens_filtered_list(self):
        self.open_txt()
        self.select_text("決議二")
        popup = self.app.add_note()
        popup.comment.insert("1.0", "x")
        popup.tag_editor.add("Bug")
        popup.save()
        self.pump()
        self.app.show_all_notes(["Bug"])
        self.assertEqual(self.app.all_notes.selected_tags, ["Bug"])
        self.assertEqual(len(self.app.all_notes.tree.get_children()), 1)

    # ---------------------------------------------------------------- 行號與複製位置
    def test_line_gutter_and_copy_location(self):
        p = self.open_txt()
        gutter = self.app.viewer.gutter
        self.pump()
        numbers = [gutter.itemcget(i, "text") for i in gutter.find_withtag("num")]
        self.assertEqual(numbers[:3], ["1", "2", "3"])
        self.select_text("決議二")
        popup = self.app.add_note()
        popup.comment.insert("1.0", "x")
        popup.save()
        view = self.app.service.views()[0]
        self.assertEqual(view.location_label, "目前第 5 行")
        self.assertEqual(self.app.copy_location(view), f"{p}:5")
        self.assertEqual(self.root.clipboard_get(), f"{p}:5")
        win = self.app.show_all_notes()
        self.pump()
        row = win.tree.item(win.tree.get_children()[0], "values")
        self.assertEqual(row[1], "目前第 5 行")


if __name__ == "__main__":
    unittest.main()


@unittest.skipUnless(HAVE_TK, "需要 tkinter 與圖形顯示環境")
class StartupTests(TempDirCase):
    def test_starts_with_warning_when_store_has_wrong_structure(self):
        from doc_annotator import gui
        os.makedirs(self.data)
        write_bytes(os.path.join(self.data, "annotations.json"), b'{"version":1,"documents":{"k":null}}')
        root = tk.Tk()
        self.addCleanup(root.destroy)
        app = gui.build_app(self.data, root=root)
        root.update()
        self.assertTrue(app.store_banner.winfo_ismapped())
        self.assertIn("讀取失敗", app.store_banner.cget("text"))


class RevealInExplorerTests(TempDirCase):
    def test_explorer_is_started_by_full_path(self):
        """只寫 explorer 的話，Windows 會先執行目前資料夾裡的同名程式。"""
        import ntpath
        from doc_annotator import gui
        p = self.path("a.txt"); write_bytes(p, b"x")
        for target in (p, self.path("不存在.txt")):       # 選取檔案、只開資料夾
            with mock.patch.object(gui, "IS_WINDOWS", True), mock.patch("subprocess.Popen") as popen, \
                    mock.patch.dict(os.environ, {"SystemRoot": r"C:\Windows"}):
                self.assertTrue(gui.reveal_in_explorer(target))
            program = popen.call_args[0][0][0]
            self.assertTrue(ntpath.isabs(program), program)
            self.assertEqual(ntpath.basename(program).lower(), "explorer.exe")
