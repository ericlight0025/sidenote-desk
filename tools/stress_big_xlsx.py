# 壓力測試腳本：在專案根目錄執行，例如 python tools/stress_notes.py 300 500 1000 5000 10000
import sys, os, time, tempfile, random
sys.path.insert(0, os.getcwd())
from samples.fakedocs import build_xlsx
from doc_annotator.store import AnnotationStore, Annotation
from doc_annotator.service import AnnotationService
from doc_annotator.anchoring import CellSelection
random.seed(2)
d=tempfile.mkdtemp(); p=os.path.join(d,"big.xlsx")
rows=[[f"K{r}"]+[r*7+c for c in range(1,20)] for r in range(1,49901)]   # 49,900 列 × 20 欄 ≈ 99.8 萬格
t=time.perf_counter(); build_xlsx(p,[("資料",rows)]); print(f"建立 99.8 萬格活頁簿 {time.perf_counter()-t:.1f}s, 檔案 {os.path.getsize(p)/1e6:.1f}MB")
s=AnnotationStore(os.path.join(d,"data")); s.load(); svc=AnnotationService(s)
t=time.perf_counter(); svc.open(p); print(f"開檔（解析 99.8 萬格）{time.perf_counter()-t:.1f}s")
for i in range(500):
    r=random.randint(2,49000); c=random.randint(2,15)
    a,ex=svc.preview(CellSelection("資料",r,c,r+1,c+1))
    s._doc_entry(svc.doc_key,create=True)["annotations"].append(Annotation.new(svc.doc_key,p,f"n{i}",ex,a).to_dict())
s.save()
build_xlsx(p,[("資料",[["新插入的說明列"]]*3+rows)])  # 上方插 3 列
t=time.perf_counter(); svc.open(p); vs=svc.views(); dt=time.perf_counter()-t
st={}
for v in vs: st[v.resolution.state]=st.get(v.resolution.state,0)+1
ok=sum(1 for v in vs if v.resolution.selection and v.resolution.selection.r1==v.annotation.anchor["r1"]+3)
print(f"插 3 列後重開並重新定位 500 則：{dt:.1f}s，{st}，位置正確（下移 3 列）{ok}/500")
