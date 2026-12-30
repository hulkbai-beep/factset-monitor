"""Has somebody changed a cell of the Sheet that is typed by hand? (texts, dates, parameters, links; no formulas; the tab 原始数据 is compared by selftest.py)

  python3 typed.py <export of the Sheet .xlsx>            lists every difference from ../typed.json, the state after the last update
  python3 typed.py <export of the Sheet .xlsx> --store    the same, then the present state becomes ../typed.json

Before an update every line is a change that somebody else made, most likely the user: keep it, or ask. After your own update every line must be one of your own changes;
then --store, so that the next update starts from here. Cells that only choose what is shown (OPTION) are printed as NOTE and do not count.
Exit code: 0 no difference, 1 differences, 2 there is no ../typed.json yet."""
import sys,os,json,datetime as dt
from difflib import SequenceMatcher
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as L,range_boundaries
STORE=os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),'typed.json')
OPTION={('单个板块','B4'),('板块增速','B4'),('板块增速','B5'),('财报季','B4'),('财报季','B20')}
def plain(v): return v if isinstance(v,(str,int,float)) else v.isoformat().removesuffix('T00:00:00') if isinstance(v,(dt.datetime,dt.date)) else str(v)      # dates, times and durations as text
def read(path):                                           # {tab: [[row, {column: value}], ...]}, only rows with a typed cell
    out={}
    for ws in load_workbook(path):
        if ws.title=='原始数据': continue
        filled=set()                                      # an array formula stands in its first cell only, the cells that it fills look like typed ones
        for ref in ws.array_formulae.values(): a,b,c,d=range_boundaries(ref); filled|={(r,x) for r in range(b,d+1) for x in range(a,c+1)}
        rows=out.setdefault(ws.title,[])
        for row in ws.iter_rows():
            v={L(c.column):plain(c.value) for c in row if c.value is not None and c.data_type!='f' and (c.row,c.column) not in filled}
            if v: rows.append([row[0].row,v])
    return out
def q(v):                                                 # a value on one line: a break inside a cell as ⏎, a number not in quotes, so that a number that became text can be told from the number
    if v is None: return 'empty'
    if isinstance(v,(int,float)): return f'{v} ({"yes or no" if isinstance(v,bool) else "number"})'
    return '“'+v[:700].replace('\n','⏎')+(f' (cut here, {len(v)} characters)' if len(v)>700 else '')+'”'
def align(x,y):                                           # which old row became which new one, in order: the pairing with the most equal cells. Rows without a partner were removed or are new
    if len(x)==len(y): return list(zip(range(len(x)),range(len(y))))
    s=lambda i,j:sum(y[j][1].get(k)==v for k,v in x[i][1].items()); n,m=len(x),len(y); best=[[0]*(m+1) for _ in range(n+1)]
    for i in range(n-1,-1,-1):
        for j in range(m-1,-1,-1): best[i][j]=max(best[i+1][j],best[i][j+1],s(i,j)+best[i+1][j+1] if s(i,j) else 0)
    i=j=0; out=[]
    while i<n or j<m:
        if i<n and j<m and s(i,j) and best[i][j]==s(i,j)+best[i+1][j+1]: out.append((i,j)); i+=1; j+=1
        elif i<n and best[i][j]==best[i+1][j]: out.append((i,None)); i+=1
        else: out.append((None,j)); j+=1
    return out
def change(a,b):                                          # of two texts only the part that differs, with the words around it: a remark at the end of a long text must not get lost
    if not(isinstance(a,str) and isinstance(b,str)): return f'was {q(a)}, now {q(b)}'
    n=min(len(a),len(b)); i=next((k for k in range(n) if a[k]!=b[k]),n); j=next((k for k in range(n-i) if a[-1-k]!=b[-1-k]),n-i); i,j=max(0,i-25),max(0,j-25)
    x,y=[('…' if i else '')+t[i:len(t)-j]+('…' if j else '') for t in(a,b)]; return f'was {q(x)}, now {q(y)}'
def compare(old,new):                                     # [(tab, cell or row, text)]
    whole=lambda r:', '.join(f'{k} {q(v)}' for k,v in r.items()); out=[]
    out+=[(t,'tab','is gone') for t in old if t not in new]+[(t,'tab',f'is new, with {sum(len(r[1]) for r in new[t])} typed cells') for t in new if t not in old]
    for t in (t for t in old if t in new):
        a,b=old[t],new[t]; key=lambda R:[json.dumps(r[1],ensure_ascii=False,sort_keys=True) for r in R]
        for op,i,j,k,l in SequenceMatcher(None,key(a),key(b),autojunk=False).get_opcodes():
            if op=='equal': continue
            for p,n in align(a[i:j],b[k:l]):
                if n is None: out.append((t,f'row {a[i+p][0]} (old number)','is gone: '+whole(a[i+p][1]))); continue
                if p is None: out.append((t,f'row {b[k+n][0]}','is new: '+whole(b[k+n][1]))); continue
                x,y=a[i+p][1],b[k+n][1]; out+=[(t,f'{c}{b[k+n][0]}',change(x.get(c),y.get(c))) for c in sorted({*x,*y},key=lambda c:(len(c),c)) if x.get(c)!=y.get(c)]
    return out
if __name__=='__main__':
    A=[x for x in sys.argv[1:] if x!='--store']
    if len(A)!=1 or not os.path.isfile(A[0]): sys.exit(__doc__)
    new=read(A[0]); n=sum(len(r[1]) for R in new.values() for r in R); old=json.load(open(STORE,encoding='utf-8')) if os.path.exists(STORE) else None
    D=compare(old,new) if old is not None else []; seen=[d for d in D if d[:2] in OPTION]; D=[d for d in D if d not in seen]
    for t,c,x in seen: print(f'NOTE {t}!{c} {x}: a choice of what is shown, leave it')
    for t,c,x in D: print(f'TYPED {t}!{c} {x}')
    if '--store' in sys.argv: json.dump(new,open(STORE,'w',encoding='utf-8'),ensure_ascii=False,separators=(',',':')); print(f'stored: {n} typed cells')
    elif old is None: print(f'there is no typed.json yet. {n} typed cells in the Sheet: read them once, then store them with --store'); sys.exit(2)
    print(f'{len(D)} changes in cells that are typed by hand'); sys.exit(bool(D) and '--store' not in sys.argv)
