"""단가표 엑셀 → index.html 빌드. 사용: python3 build.py
새 단가표가 오면 data/ 폴더의 엑셀을 교체하고 SOURCES의 날짜를 고친 뒤 실행."""
import openpyxl, json, pathlib
HERE=pathlib.Path(__file__).parent
SOURCES=[("세광화스너","2026-05-18","data/세광화스너_20260518.xlsx"),
         ("오메가화스너","2026-06-01","data/오메가화스너_20260601.xlsx")]
vendors=[];items=[];rows=[]
def ii(n):
    if n not in items: items.append(n)
    return items.index(n)
def num(v):
    if isinstance(v,float) and v.is_integer(): return int(v)
    return v
for vi,(name,date,f) in enumerate(SOURCES):
    ws=openpyxl.load_workbook(HERE/f,read_only=True,data_only=True).worksheets[0]
    prev=None;n=0
    for r in ws.iter_rows(min_row=5,values_only=True):
        if not any(v is not None for v in r): continue
        it,spec,price,pack,small,inp=(list(r)+[None]*6)[:6]
        if not isinstance(it,str): it=prev   # 품목명 깨진 행 → 직전 품목
        prev=it
        small=None if small in (0,None,'0') else str(small)
        inp=round(inp,2) if isinstance(inp,(int,float)) else None
        rows.append([vi,ii(it.strip()),str(spec).strip(),num(price),num(pack),small,inp]); n+=1
    vendors.append({"name":name,"date":date,"count":n})
data=json.dumps({"vendors":vendors,"items":items,"rows":rows},ensure_ascii=False,separators=(',',':')).replace('</','<\\/')
t=(HERE/'template.html').read_text()
(HERE/'index.html').write_text(t.replace('__DATA__',data))
print(f"{len(rows)}개 규격, {len(vendors)}개 구매처 → index.html")
