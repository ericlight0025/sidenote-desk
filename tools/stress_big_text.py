# 壓力測試腳本：在專案根目錄執行，例如 python tools/stress_notes.py 300 500 1000 5000 10000
import sys, os, time, tempfile, random
sys.path.insert(0, os.getcwd())
from doc_annotator.store import AnnotationStore, Annotation
from doc_annotator.service import AnnotationService
from doc_annotator.anchoring import TextSelection
random.seed(3)
d=tempfile.mkdtemp(); p=os.path.join(d,"Big.java")
lines=[("    return null;" if k%5==0 else f"    total += item{k}.price * qty;") for k in range(100000)]
open(p,"w",encoding="utf-8").write("\n".join(lines))
s=AnnotationStore(os.path.join(d,"data")); s.load(); svc=AnnotationService(s)
t=time.perf_counter(); svc.open(p); print(f"10 萬行 Java（{os.path.getsize(p)/1e6:.1f}MB）開檔 {time.perf_counter()-t:.2f}s")
want={}
for i in range(1000):
    k=random.randrange(1,99990); b=svc.loaded.doc.blocks[k]
    a,ex=svc.preview(TextSelection(b.start+4,b.end))
    ann=Annotation.new(svc.doc_key,p,f"n{i}",ex,a); s._doc_entry(svc.doc_key,create=True)["annotations"].append(ann.to_dict()); want[ann.id]=k
s.save()
new=["// header"]*200+lines[:50000]+["// middle"]*77+lines[50000:]
open(p,"w",encoding="utf-8").write("\n".join(new))
t=time.perf_counter(); svc.open(p); vs=svc.views(); dt=time.perf_counter()-t
st={}; ok=wrong=0
for v in vs:
    st[v.resolution.state]=st.get(v.resolution.state,0)+1
    if v.resolution.selection:
        k=want[v.annotation.id]; exp=k+200+(77 if k>=50000 else 0)+1
        (ok:=ok+1) if v.line==exp else (wrong:=wrong+1)
print(f"上方插 200 行、中間插 77 行後重開並定位 1,000 則：{dt:.2f}s，{st}，自動定位正確 {ok}、錯誤 {wrong}")
