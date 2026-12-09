# 壓力測試腳本：在專案根目錄執行，例如 python tools/stress_notes.py 300 500 1000 5000 10000
import sys, os, time, tempfile, random
sys.path.insert(0, os.getcwd())
from doc_annotator import gui
from doc_annotator.store import Annotation
from doc_annotator.anchoring import TextSelection
d = tempfile.mkdtemp(); p = os.path.join(d, "big.java")
open(p, "w", encoding="utf-8").write("\n".join(f"int v{k} = f({k});" for k in range(20000)))
for n in [int(x) for x in sys.argv[1:]]:
    data = tempfile.mkdtemp()
    app = gui.build_app(data)
    app.open_path(p); app.root.update()
    svc = app.service; doc = svc.loaded.doc
    for k in range(n):
        b = doc.blocks[k * (len(doc.blocks) // n)]
        anchor, ex = svc.preview(TextSelection(b.start, b.end))
        svc.store._doc_entry(svc.doc_key, create=True)["annotations"].append(
            Annotation.new(svc.doc_key, p, f"note {k}", ex, anchor, ["壓測"]).to_dict())
    svc.store.save()
    t = time.perf_counter(); app.open_path(p); app.root.update(); t_open = time.perf_counter() - t
    t = time.perf_counter(); w = app.show_all_notes(); app.root.update(); t_all = time.perf_counter() - t
    print(f"單一文件 {n:,} 則註記：開檔＋畫出卡片 {t_open:.2f}s；全部註記視窗 {t_all:.2f}s（{len(w.tree.get_children())} 列）", flush=True)
    app.root.destroy()
