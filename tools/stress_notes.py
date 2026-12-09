# 壓力測試腳本：在專案根目錄執行，例如 python tools/stress_notes.py 300 500 1000 5000 10000
"""壓力測試：註記數 300/500/1000/5000/10000。"""
import sys, os, time, json, random, tempfile, shutil, statistics
sys.path.insert(0, os.getcwd())
from doc_annotator.store import AnnotationStore, Annotation
from doc_annotator.service import AnnotationService
from doc_annotator.anchoring import TextSelection, CellSelection
from samples.fakedocs import build_docx, build_xlsx

random.seed(1)
TAGS = ["待確認", "Bug", "問題", "TODO", "財務", "法務", "SQL效能", "UI"]

def make_corpus(root, n_files=50):
    """50 份文件：每種格式 10 份；java/sql/txt 各 3,000 行，xlsx 2,000 列×8 欄，docx 1,500 段。"""
    files = []
    for i in range(10):
        for ext in ("java", "sql", "txt"):
            p = os.path.join(root, f"f{i}.{ext}")
            lines = [f"line {k} of file {i}: value_{k} = compute({k}, '{ext}');" for k in range(3000)]
            open(p, "w", encoding="utf-8").write("\n".join(lines))
            files.append(p)
        p = os.path.join(root, f"w{i}.docx")
        build_docx(p, [f"第 {k} 段：專案 {i} 的說明文字，編號 P{k:05d}。" for k in range(1500)])
        files.append(p)
        p = os.path.join(root, f"x{i}.xlsx")
        build_xlsx(p, [("資料", [[f"R{r}C{c}" if c % 2 else r * 10 + c for c in range(8)] for r in range(2000)])])
        files.append(p)
    return files

def build_store(data_dir, files, n):
    """直接產生 n 則註記（每次 add 都要整檔重寫，太慢，這裡改成一次寫入；單筆新增的成本另外量）。"""
    store = AnnotationStore(data_dir); store.load()
    svc = AnnotationService(store)
    per = {}
    for i in range(n):
        f = files[i % len(files)]
        per.setdefault(f, []).append(i)
    for f, idxs in per.items():
        svc.open(f)
        doc = svc.loaded.doc
        for i in idxs:
            if f.endswith(".xlsx"):
                r = random.randint(1, 1990); c = random.randint(1, 6)
                sel = CellSelection("資料", r, c, r + random.randint(0, 3), c + random.randint(0, 1))
            else:
                b = random.randint(0, len(doc.blocks) - 2)
                blk = doc.blocks[b]
                s = blk.start + random.randint(0, 5); e = min(blk.end, s + random.randint(8, 30))
                sel = TextSelection(s, e)
            anchor, ex = svc.preview(sel)
            a = Annotation.new(svc.doc_key, f, f"留言 #{i} 測試 {random.choice(['退款', '稅率', '排序', '驗收', '效能'])}",
                               ex, anchor, random.sample(TAGS, random.randint(0, 3)))
            store._doc_entry(svc.doc_key, create=True)["annotations"].append(a.to_dict())
        store.save()  # svc.open 會重讀磁碟，所以每份文件寫完就存
    return store

def timed(fn, repeat=1):
    ts = []
    for _ in range(repeat):
        t = time.perf_counter(); r = fn(); ts.append(time.perf_counter() - t)
    return r, statistics.median(ts)

def main(steps):
    work = tempfile.mkdtemp(prefix="stress-")
    docs = os.path.join(work, "docs"); os.makedirs(docs)
    t = time.perf_counter(); files = make_corpus(docs); print(f"語料：50 份文件建立 {time.perf_counter()-t:.1f}s", flush=True)
    print("| 註記數 | JSON 大小 | 啟動讀取 | 新增 1 則 | 開 1 份文件＋定位 | 全部註記(全部) | 標籤篩選 | 文件改版後全部重新定位 |")
    print("|---|---|---|---|---|---|---|---|")
    for n in steps:
        data = os.path.join(work, f"data{n}")
        build_store(data, files, n)
        size = os.path.getsize(os.path.join(data, "annotations.json"))
        def load():
            s = AnnotationStore(data); s.load(); return s
        store, t_load = timed(load, 3)
        svc = AnnotationService(store)
        # 新增 1 則（含鎖檔、重讀、整檔寫入）
        svc.open(files[0]); i = svc.loaded.doc.text.index("value_5 ")
        anchor, ex = svc.preview(TextSelection(i, i + 7))
        _, t_add = timed(lambda: svc.add(anchor, ex, "新增測試", ["Bug"]), 5)
        # 開一份文件並計算全部卡片的定位
        def open_one():
            svc.open(files[4]); return svc.views()   # xlsx
        views, t_open = timed(open_one, 3)
        _, t_all = timed(lambda: svc.all_views(), 1)
        res, t_tag = timed(lambda: svc.all_entries(["待確認", "Bug"], "all"), 3)
        # 改版：每份文字檔上方插 50 行，再全部重新定位
        bak = os.path.join(work, "bak"); shutil.copytree(docs, bak)
        for f in files:
            if f.endswith((".java", ".sql", ".txt")):
                src = open(f, encoding="utf-8").read()
                open(f, "w", encoding="utf-8").write("// inserted\n" * 50 + src)
        allv, t_reloc = timed(lambda: svc.all_views(), 1)
        states = {}
        for v, _ in allv:
            states[v.resolution.state] = states.get(v.resolution.state, 0) + 1
        shutil.rmtree(docs); shutil.copytree(bak, docs); shutil.rmtree(bak)
        print(f"| {n:,} | {size/1e6:.1f} MB | {t_load*1000:.0f} ms | {t_add*1000:.0f} ms | {t_open*1000:.0f} ms（{len(views)} 則）| "
              f"{t_all:.2f} s | {t_tag*1000:.0f} ms（{len(res)} 則）| {t_reloc:.2f} s {states} |", flush=True)
    shutil.rmtree(work)

if __name__ == "__main__":
    main([int(x) for x in sys.argv[1:]] or [300, 500, 1000, 5000, 10000])
