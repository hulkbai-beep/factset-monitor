"""Make a new tracker: the template of this skill filled with the issues that are stored already. Upload the result once; from then on every issue goes in with to_sheet.py --requests.

  python3 new_tracker.py <raw_rows.json> <out.xlsx> [<weeks.json>]

raw_rows.json: the rows of all issues (to_sheet.py --append). At least four quarters of growth by sector must be in them, which takes about seven months of issues; a full year is better.
weeks.json, optional: {"2031-01-10":{"change":"G列","topic":"H列","caution":"I列"}, ...}, the hand-written columns of 每周要点. Cells without a text say 没有记录.
The PDF links come from files.json. Parameters (quarters, years, start of the share price comparison) are set from the newest issue; read them once in 参数和说明.
Then: Drive create_file with contentMimeType application/vnd.openxmlformats-officedocument.spreadsheetml.sheet (it becomes a Google Sheet), get_spreadsheet, and write the id of the Sheet and the sheetId of
every tab into config.json: {"sheet_id":"...","tabs":{"总览":0,...}}. Google adds empty rows below 原始数据: delete them with the request that this program prints (to_sheet.py wants the exact row count). Export it again and run check_sheet.py. The file only calculates in Google Sheets, not in Excel or LibreOffice."""
import sys,os,re,json,copy,datetime as dt
from openpyxl import load_workbook
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.styles import Font,Alignment
from paths import WORK,files
from to_sheet import FMT,quarter
TOKEN=2030                                        # the year in the template
def text(c): v=c.value; return v.text if isinstance(v,ArrayFormula) else v
def put(c,s): c.value=ArrayFormula(c.value.ref,s) if isinstance(c.value,ArrayFormula) else s
def years(wb,y):                                  # the template's 2029, 2030, 2031 become y-1, y, y+1, in cells, formulas, charts and the name of the yearly tab
    f=lambda s:re.sub(rf'(?<!\d)({TOKEN-1}|{TOKEN}|{TOKEN+1})(?!\d)',lambda m:str(int(m[0])-TOKEN+y),s)
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                s=text(c)
                if isinstance(s,str): n=f(s); n!=s and put(c,n)
                elif s==TOKEN and ws.title.endswith('全年'): c.value=y
        for ch in ws._charts:
            for s in ch.series:
                for r in (s.val and s.val.numRef,s.cat and s.cat.strRef,s.cat and s.cat.numRef,s.tx and s.tx.strRef):
                    if r: r.f=f(r.f)
            if ch.title:
                for p in ch.title.tx.rich.p:
                    for r in p.r or []: r.t=f(r.t)
    wb[f'{TOKEN}全年'].title=f'{y}全年'
def main(raw,out,weeks=None):
    R=json.load(open(raw)); W=json.load(open(weeks)) if weeks else {}; days=sorted({r[0] for r in R}); last=days[-1]
    growth=lambda d=None:{r[2] for r in R if r[1]=='盈利增速' and r[3]=='信息技术' and r[4]=='本期' and d in(None,r[0])}
    Q=sorted(p for p in growth() if 'Q' in p)[-4:]; Y=sorted(p for p in growth() if p.endswith('全年') and p in {x for d in days[-6:] for x in growth(d)})
    nx=lambda q:f'{int(q[:4])+(q[5]=="4")}Q{int(q[5])%4+1}'
    if len(Q)<4 or any(nx(a)!=b for a,b in zip(Q,Q[1:])): sys.exit(f'STOP: the issues give the growth by sector only for {Q}: four quarters in a row are needed. Read older issues first')
    if len(Y)<2: sys.exit(f'STOP: the issues give only {Y} as full years')
    now=[y for y in Y if y in growth(last)] or Y; y1=int(now[0][:4]); wb=load_workbook(os.path.join(WORK,'assets','tracker_template.xlsx')); years(wb,y1)
    px=sorted({r[2][:10] for r in R if r[1]=='股价（行业ETF）'}); base=[p for p in px if p<=f'{y1-1}-12-31' and p[5:]>='12-26']; p=wb['参数和说明']
    if not px: sys.exit('STOP: no closing prices (股价（行业ETF）) are stored')
    for r,v in zip(range(6,12),Q+[f'{y1}全年',f'{y1+1}全年']): p[f'B{r}']=v
    p['B14']=(base[-1] if base else px[0])+'收盘'
    if not base: print(f'note: no closing prices of the end of {y1-1} are stored, the share price comparison starts on {px[0]}')
    share={}; [share.__setitem__(r[2],max(r[5],share.get(r[2],0))) for r in R if r[1]=='已公布业绩公司占比']; told=max((q for q,v in share.items() if v>=.7),default=Q[-2]); s=wb['财报季']; s['B4']=told; s['B20']=f'{int(told[:4])-(told[5]=="1")}Q{(int(told[5])+2)%4+1}'
    s0=[f'{y1-1}Q4']+[f'{y1}Q{i}' for i in range(1,5)]+[f'{y1}全年',f'{y1+1}全年']
    for r,q in zip(range(38,45),s0): s[f'A{r}']=q
    wb['板块增速']['B4']=f'{y1+1}全年'
    f=Font(name='Arial',size=10,color='1F2937'); ws=wb['原始数据']
    for i,r in enumerate(R,2):
        for j,v in enumerate([dt.datetime.fromisoformat(r[0])]+r[1:],1): c=ws.cell(i,j,v); c.font=f
        ws.cell(i,1).number_format='yyyy-mm-dd'; ws.cell(i,1).alignment=Alignment(horizontal='left',vertical='center'); ws.cell(i,6).number_format='0.00%' if r[1]=='10年期美债收益率' else FMT[r[6]]
    ws.auto_filter.ref=f'A1:H{len(R)+1}'
    ws=wb['每周要点']; F=files(); pat=[(text(c),isinstance(c.value,ArrayFormula),copy.copy(c._style)) for c in ws[5]]; h=ws.row_dimensions[5].height
    for r,d in enumerate(days[::-1],5):
        ws.row_dimensions[r].height=h
        for j,(v,arr,st) in enumerate(pat,1):
            c=ws.cell(r,j); c._style=copy.copy(st)
            if isinstance(v,str) and v.startswith('='): n=re.sub(r'\$([A-J])5(?!\d)',rf'$\g<1>{r}',v); c.value=ArrayFormula(c.coordinate,n) if arr else n
        ws.cell(r,1,dt.datetime.fromisoformat(d)); ws.cell(r,2,quarter(d)); w=W.get(d,{})
        for j,k in((7,'change'),(8,'topic'),(9,'caution')): ws.cell(r,j,w.get(k) or '没有记录')
        if d in F: ws.cell(r,10,'打开PDF').hyperlink=f'https://drive.google.com/file/d/{F[d]}/view'
        else: print('no Drive id in files.json for',d)
    wb.save(out); print('after the upload, with the sheetId and the rowCount of 原始数据: '+json.dumps({'deleteDimension':{'range':{'sheetId':'<sheetId>','dimension':'ROWS','startIndex':len(R)+1,'endIndex':'<rowCount>'}}},ensure_ascii=False)); print(f'{out}: {len(days)} issues, {len(R)} rows | quarters {Q} | years {y1}, {y1+1} | shares from {p["B14"].value}')
if __name__=='__main__': main(*sys.argv[1:4]) if len(sys.argv) in(3,4) else sys.exit(__doc__)
