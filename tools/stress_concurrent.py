# 壓力測試腳本：在專案根目錄執行，例如 python tools/stress_notes.py 300 500 1000 5000 10000
import sys, os, time, tempfile, multiprocessing as mp, json
sys.path.insert(0, os.getcwd())
from doc_annotator.store import AnnotationStore, Annotation

def worker(args):
    data, n, wid = args
    s = AnnotationStore(data); s.load()
    t = time.perf_counter(); errs = 0
    for i in range(n):
        try:
            s.add(Annotation.new(f"doc{wid % 5}", f"/d/doc{wid % 5}.txt", f"w{wid}-{i}", "e", {"type": "text"}, ["壓測"]))
        except Exception as e:
            errs += 1
    return time.perf_counter() - t, errs

if __name__ == "__main__":
    base = int(sys.argv[1]) if len(sys.argv) > 1 else 0
    data = tempfile.mkdtemp()
    if base:
        s = AnnotationStore(data); s.load()
        for i in range(base):
            s._doc_entry("seed", create=True)["annotations"].append(
                Annotation.new("seed", "/d/seed.txt", f"seed{i}", "e", {"type": "text"}).to_dict())
        s.save()
    procs, per = 8, 50
    t = time.perf_counter()
    with mp.Pool(procs) as pool:
        res = pool.map(worker, [(data, per, w) for w in range(procs)])
    wall = time.perf_counter() - t
    s = AnnotationStore(data); s.load()
    got = len(s.all_annotations()) - base
    ids = [a.id for a in s.all_annotations()]
    print(f"既有 {base:,} 則；{procs} 個程序 × {per} 次新增 = {procs*per} 次 → 實際寫入 {got} 則，"
          f"UUID 重複 {len(ids)-len(set(ids))}，錯誤 {sum(e for _, e in res)}，總耗時 {wall:.1f}s，"
          f"殘留鎖檔 {os.path.exists(os.path.join(data,'annotations.lock'))}，暫存檔 {len([f for f in os.listdir(data) if f.endswith('.tmp')])}")
