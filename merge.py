"""새 단가표를 구매처 마스터에 병합: 품목+사양이 같으면 덮어쓰기, 없으면 추가, 기존에만 있는 행은 유지.
사용: python3 merge.py 구매처명 새단가표.xlsx   → data/구매처명.xlsx 갱신 후 python3 build.py"""
import openpyxl, re, sys, pathlib
HERE=pathlib.Path(__file__).parent
HDR=['품목','사양','단가','포장','소포장','쇼핑몰입고단가','비고']
def read(p):
    ws=openpyxl.load_workbook(p,read_only=True,data_only=True).worksheets[0]
    allr=list(ws.iter_rows(values_only=True))
    title=next((str(r[0]) for r in allr[:3] if r and r[0]),'')
    rows=[];prev=None
    for r in allr[4:]:
        if not r or not any(v is not None for v in r): continue
        r=(list(r)+[None]*7)[:7]
        if not isinstance(r[0],str): r[0]=prev      # 품목명 깨진 행 → 직전 품목
        prev=r[0]; r[0]=r[0].strip(); r[1]=str(r[1]).strip()
        rows.append(r)
    return title,rows
def date_of(title):
    m=re.search(r'(\d{4})\.(\d{1,2})\.(\d{1,2})',title)
    return f"{m[1]}-{int(m[2]):02d}-{int(m[3]):02d}" if m else ''
def merge(vendor,newfile):
    master=HERE/'data'/f'{vendor}.xlsx'
    ntitle,new=read(newfile)
    old=read(master)[1] if master.exists() else []
    idx={}
    for i,r in enumerate(old): idx.setdefault((r[0],r[1]),[]).append(i)
    used={};add=upd=same=0
    for r in new:
        k=(r[0],r[1]);slots=idx.get(k,[]);n=used.get(k,0)
        if n<len(slots):                       # 같은 품목+사양 → 덮어쓰기
            i=slots[n];used[k]=n+1
            if old[i]!=r: old[i]=r;upd+=1
            else: same+=1
        else: old.append(r);add+=1             # 새 규격 → 추가
    wb=openpyxl.Workbook();ws=wb.active;ws.title='단가표'
    ws.append([ntitle or f'{vendor} 단가표']);ws.append([f'병합 원본: {pathlib.Path(newfile).name}']);ws.append([]);ws.append(HDR)
    for r in old: ws.append(r)
    wb.save(master)
    print(f'{vendor}: 덮어쓰기 {upd} · 동일 {same} · 추가 {add} · 기존유지 {len(old)-upd-same-add} → 총 {len(old)} (시행 {date_of(ntitle)})')
if __name__=='__main__': merge(sys.argv[1],sys.argv[2])
