# 壓力測試：1 萬則註記時的搜尋速度。在專案根目錄執行：python tools/stress_search.py
import sys, os, time, tempfile
sys.path.insert(0, os.getcwd())
from doc_annotator import gui
from doc_annotator.store import Annotation
from doc_annotator.anchoring import TextSelection
d = tempfile.mkdtemp(); p = os.path.join(d, "big.java")
open(p, "w", encoding="utf-8").write("\n".join(f"int v{k} = f({k});" for k in range(20000)))
n=10000; data = tempfile.mkdtemp(); app = gui.build_app(data); app.open_path(p); svc=app.service; doc=svc.loaded.doc
for k in range(n):
    b = doc.blocks[k * 2]; anchor, ex = svc.preview(TextSelection(b.start, b.end))
    svc.store._doc_entry(svc.doc_key, create=True)["annotations"].append(Annotation.new(svc.doc_key, p, f"第 {k} 則 退款金額處理方式待確認", ex, anchor, ["壓測"]).to_dict())
svc.store.save(); app.open_path(p); w = app.show_all_notes(); app.root.update()
for q in ["退款", "退款金額處理方試", "ordrs zzz", "v123"]:
    w.search.var.set(q); t=time.perf_counter(); w.apply_filter(); app.root.update(); print(f"全部註記 1 萬則 搜尋「{q}」：{time.perf_counter()-t:.2f}s，{len(w.tree.get_children())} 列")
for q in ["退款", "退款金額處理方試"]:
    t=time.perf_counter(); app._on_card_search(q); app.root.update(); print(f"右側卡片 1 萬則 搜尋「{q}」：{time.perf_counter()-t:.2f}s")
