"""data/의 구매처 마스터 엑셀 → index.html. 사용: python3 build.py"""
import json, pathlib
from merge import read, date_of
HERE=pathlib.Path(__file__).parent
VENDORS=['세광화스너','오메가화스너','대상국제교역']   # 화면 표시 순서
vendors=[];items=[];rows=[];ix={}
def num(v): return int(v) if isinstance(v,float) and v.is_integer() else v
for vi,name in enumerate(VENDORS):
    title,data=read(HERE/'data'/f'{name}.xlsx')
    for it,spec,price,pack,small,inp,note in data:
        if it not in ix: ix[it]=len(items);items.append(it)
        small=None if small in (0,None,'0') else str(small)
        inp=round(inp,2) if isinstance(inp,(int,float)) else None
        rows.append([vi,ix[it],spec,num(price),num(pack),small,inp,(str(note).strip() or None) if note else None])
    vendors.append({"name":name,"date":date_of(title),"count":len(data)})
data=json.dumps({"vendors":vendors,"items":items,"rows":rows},ensure_ascii=False,separators=(',',':')).replace('</','<\\/')
(HERE/'index.html').write_text((HERE/'template.html').read_text().replace('__DATA__',data))
print(' · '.join(f"{v['name']} {v['count']}개({v['date']})" for v in vendors),'→ index.html')
