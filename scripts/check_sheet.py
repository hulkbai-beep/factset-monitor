"""Check of an exported Sheet (.xlsx): works every number out again from the tab 原始数据, without using the Sheet's formulas, and compares cell by cell.

  python3 check_sheet.py <export of the Sheet .xlsx> [<raw_rows.json>]        with raw_rows.json it also compares the tab 原始数据 with the local rows, row by row

Covered: all formula cells of all tabs (the program counts them and names those it did not compare), plus the lists of sectors, the headline sentences, the PDF links,
parameters that should have moved on with the newest issue, and temporary tabs that were left behind.
Not covered: texts and numbers written by hand, colours, pictures of the charts. Look at those yourself.
The last line is 'all assertions passed', or 'NOT OK' with the number of cells that differ; every such cell is listed as: tab, cell, what the Sheet shows, what it should show.
Lines that begin with NOTE are no errors, but somebody has to read them.
The positions of the tables are fixed below. When a row or column has been inserted in the Sheet, the program says which heading it did not find."""
import openpyxl,sys,re,os,json,calendar,collections,datetime
from decimal import Decimal,ROUND_HALF_UP
from openpyxl.utils import get_column_letter as COL,column_index_from_string as NUM
if len(sys.argv)<2: print(__doc__); sys.exit(1)
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
from paths import files; FILE=files()
from to_sheet import quarter
wb=openpyxl.load_workbook(sys.argv[1],data_only=True); wf=openpyxl.load_workbook(sys.argv[1])
S=['标普500','信息技术','通信服务','可选消费','必需消费','医疗保健','金融','工业','能源','原材料','房地产','公用事业']; E=S[1:]; IT='信息技术'
bad=[]; seen=collections.defaultdict(set); typed=[]; gone=[]; notes=[]
iso=lambda v:v.date().isoformat() if isinstance(v,datetime.datetime) else str(v)[:10]
none=lambda v:v is None or v==''
def formula(c): v=c.value; return isinstance(getattr(v,'text',v),str) and getattr(v,'text',v).startswith('=')
def stop(text): print('NOT OK:',text); sys.exit(1)
def eq(ws,cell,want,tol=1e-8,spill=False):
    """the cell must show `want`: a number, a text, a date as 'YYYY-MM-DD', or None for an empty cell"""
    got=ws[cell].value; seen[ws.title].add(cell)
    if want is None: ok=none(got)
    elif isinstance(want,str): ok=(iso(got) if isinstance(got,datetime.datetime) else got)==want
    else: ok=isinstance(got,(int,float)) and not isinstance(got,bool) and abs(got-want)<=tol*max(1,abs(want))
    if not ok: bad.append((ws.title,cell,got,want))
    if not spill and not formula(wf[ws.title][cell]): gone.append((ws.title,cell)) if none(got) else typed.append((ws.title,cell,got))
def has(ws,cell,part,start=False):
    """a sentence made by a formula: it must contain `part`, or begin with it"""
    x=str(ws[cell].value or ''); seen[ws.title].add(cell)
    if not (x.startswith(part) if start else part in x): bad.append((ws.title,cell,ws[cell].value,('' if start else '… ')+part+' …'))
    if not formula(wf[ws.title][cell]): typed.append((ws.title,cell,ws[cell].value))
def head(ws,cell,text):
    v=ws[cell].value
    if text not in str(v or ''): stop(f'{ws.title}!{cell} should contain “{text}” but shows {v!r}: rows or columns have moved, or the heading was changed. Adapt the positions in check_sheet.py.')
def rnd(x,n): r=str(Decimal(repr(round(x,10))).quantize(Decimal(1).scaleb(-n),ROUND_HALF_UP)); return r if float(r) else r.lstrip('-')      # Sheets writes 0%, not -0%
pct=lambda x,n=1:rnd(x*100,n)+'%'
md=lambda d:f'{int(d[5:7])}月{int(d[8:10])}日'
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value,str) and re.match(r'#(REF|N/A|VALUE|NAME|DIV|NUM|ERROR|NULL)',c.value): bad.append((ws.title,c.coordinate,c.value,'no error'))
print('error values:',len(bad))
# ------------------------------------------------------------------ 原始数据
N=collections.defaultdict(dict); src={}; where={}; twice=collections.defaultdict(list); order=[]
for i,r in enumerate(wb['原始数据'].iter_rows(min_row=2,max_col=8,values_only=True),2):
    if not r[0]:
        if any(not none(x) for x in r): stop(f'原始数据 row {i} has no date')
        continue
    d=iso(r[0]); k=(d,)+tuple(r[1:5])
    if not isinstance(r[5],(int,float)): stop(f'原始数据 row {i}: the value is not a number: {r[5]!r}')
    if k in where: twice[d].append((where[k],i,k[1:],r[5]))
    where[k]=i; N[d,r[1],r[3],r[4]][r[2]]=r[5]; src[k]=r[7]
    if not order or order[-1]!=d: order.append(d)
if twice: stop('rows that stand twice in 原始数据, the Sheet would average them: '+'; '.join(f'issue {d}: {len(v)} rows, for example rows {v[0][0]} and {v[0][1]} {v[0][2]}' for d,v in sorted(twice.items()))+'. Delete the second set.')
if order!=sorted(set(order)): stop(f'原始数据 is not sorted by issue, or an issue stands in two places: {[a for a,b in zip(order,order[1:]) if a>=b][:3]}')
for (d,ind,per,k),x in sorted((lambda z:[z.setdefault((k[0],k[1],k[2],k[4]),set()).add(k[3]) for k in where if k[0]==order[-1] and k[1] in('盈利增速','营收增速','净利率','远期市盈率') and '均值' not in k[4]] and z)({}).items()):
    if 1<len(x)<12: stop(f'issue {d}: {ind} {per} {k} lacks {"、".join(s for s in S if s not in x)}')
if len(sys.argv)>2:
    old=json.load(open(sys.argv[2])); now=[[str(r[0])[:10]]+list(r[1:]) for r in wb['原始数据'].iter_rows(min_row=2,max_col=8,values_only=True) if r[0]]
    k=next((i for i,(a,b) in enumerate(zip(now,old)) if a[:5]+a[6:]!=b[:5]+b[6:] or abs(a[5]-b[5])>1e-9),min(len(now),len(old)))
    if not k==len(now)==len(old): bad.append(('原始数据',f'row {k+2}',f'{len(now)} rows, here '+(str(now[k]) if k<len(now) else 'nothing'),f'{len(old)} rows as in {os.path.basename(sys.argv[2])}, here '+(str(old[k]) if k<len(old) else 'nothing')))
def v(d,ind,sec='标普500',kind='本期',per=None):
    """the number that the Sheet's AVERAGEIFS finds, or None when the issue does not give it"""
    m=N.get((d,ind,sec,kind)) if d else None
    if not m: return None
    if per: return m.get(per)
    if len(m)>1: stop(f'issue {d}: {ind} {sec} {kind} has numbers for several periods {sorted(m)}; the Sheet does not tell them apart and would average them')
    return next(iter(m.values()))
G=lambda d,per,s,kind='本期':v(d,'盈利增速',s,kind,per)
days=sorted({k[0] for k in where})
lastday=lambda per,s=IT,ind='盈利增速':max((d for d in days if v(d,ind,s,'本期',per) is not None),default=None)
def price(per,s):                                       # closing price of the ETF on a day that is stored as a period, for example 2030-12-31收盘
    x={m[per] for (d,ind,sec,k),m in N.items() if ind=='股价（行业ETF）' and sec==s and per in m}; return x.pop() if len(x)==1 else None if not x else stop(f'two prices for {s} {per}: {x}')
add=lambda a,b:None if a is None or b is None else a+b
dif=lambda a,b,f=1:None if a is None or b is None else (a-b)*f
div=lambda a,b:None if a is None or not b else a/b
chg=lambda a,b:None if a is None or not b else a/b-1
# ------------------------------------------------------------------ 参数和说明
pa=wb['参数和说明']; head(pa,'A6','第一个季度'); head(pa,'A15','最新一期')
Q=[pa.cell(r,2).value for r in range(6,10)]; Y1,Y2=pa['B10'].value,pa['B11'].value; flat,lim=pa['B12'].value,pa['B13'].value; base=pa['B14'].value; months=int(pa['B5'].value)
nextq=lambda q:q[:5]+str(int(q[5])+1) if q[5]<'4' else str(int(q[:4])+1)+'Q1'
if not re.fullmatch(r'20\d\d-\d\d-\d\d收盘',str(base)): stop(f'参数和说明 B14 must be a text like 2030-12-31收盘, it is {base!r}')
if any(b!=nextq(a) for a,b in zip(Q,Q[1:])): stop(f'参数和说明 B6:B9 are not four quarters in a row: {Q}')
if Y1[4:]!='全年' or Y2!=str(int(Y1[:4])+1)+'全年': stop(f'参数和说明 B10 and B11 are not two years in a row: {Y1} {Y2}')
for c,p in(('B9',Q[3]),('B10',Y1),('B11',Y2)):
    if lastday(p) is None: bad.append((pa.title,c,p,'a period for which an issue already gives the sector numbers: it was moved on too early'))
given={p for (d,ind,s,k),m in N.items() if (d,ind,s,k)==(days[-1],'盈利增速',IT,'本期') for p in m}; latest=max((p for p in given if 'Q' in p),default=''); y3=str(int(Y2[:4])+1)+'全年'     # what the newest issue gives by sector
if latest>Q[3]: bad.append((pa.title,'B6:B9',Q[3],f'{latest} as the last quarter: FactSet gives it by sector now, move the four quarters on (references/weekly.md, quarter and year changes)'))
if Y1 not in given and y3 in given and days[-1][5:7]>'03': bad.append((pa.title,'B10:B11',Y1,f'{Y2} and {y3}: FactSet gives {Y1} no more, move both years on (references/weekly.md, quarter and year changes)'))
if int(base[:4])<int(days[-1][:4])-1: notes.append(f'参数和说明 B14 still begins on {base[:10]}. Move it to the last closing prices of {int(days[-1][:4])-1}, unless the user chose this day.')
back=lambda d,n:(datetime.date.fromisoformat(d)-datetime.timedelta(n)).isoformat()
def edate(d,n): y,m=divmod(int(d[:4])*12+int(d[5:7])-1-n,12); return '%d-%02d-%02d'%(y,m+1,min(int(d[8:]),calendar.monthrange(y,m+1)[1]))
upto=lambda d,among=days:max((x for x in among if x<=d),default=None)
A=days[-1]; B4w,B13w=upto(back(A,28)),upto(back(A,91)); win=[d for d in days if d>=edate(A,months)]; new=win[::-1]
for c,w in(('B15',A),('B16',B4w),('B17',B13w),('B18',win[0]),('B19',len(win))): eq(pa,c,w)
print('latest issue',A,'| 4 weeks before',B4w,'| 13 weeks before',B13w,'| window',win[0],'to',A,len(win),'issues | quarters',*Q,'| years',Y1,Y2,'|',len(where),'raw rows')
y,m,_=(int(x) for x in(Q[3][:4]+'-'+str(int(Q[3][5])*3+1)+'-1').split('-')); y,m=(y+1,1) if m==13 else (y,m); f=(4-datetime.date(y,m,1).weekday())%7+8
has(pa,'C6',f'{y}年{m}月{f}日')
def dates(ws,first,last):
    for i,r in enumerate(range(first,last+1)): eq(ws,f'A{r}',new[i] if i<len(new) else None)
    if len(new)>last-first+1: stop(f'{ws.title}: the window has {len(new)} issues, the tab only {last-first+1} rows')
rows=lambda first,last:[(r,new[i] if i<len(new) else None) for i,r in enumerate(range(first,last+1))]
# ------------------------------------------------------------------ 板块增速
ws=wb['板块增速']; head(ws,'A8',''); per,ind=ws['B4'].value,ws['B5'].value; dates(ws,8,60)
for i,s in enumerate(S):
    head(ws,COL(2+i)+'7',s)
    for r,d in rows(8,60): eq(ws,f'{COL(2+i)}{r}',v(d,ind,s,'本期',per))
# ------------------------------------------------------------------ 板块修正: (1+last year)(1+this year)(1+next year), neighbouring issues; what FactSet restated for the same comparison date is taken out
def chain(Y1,Y2,among):
    Y0=str(int(Y1[:4])-1)+'全年'; T={}; L={}; comp={}; own={}
    for d in among:
        m=re.search('（(.+?)的预期',src.get((d,'盈利增速',Y2,'标普500','对比日预期')) or ''); comp[d]=m.group(1) if m else None
        own[d]=max((x for x in days if x<=d and any(G(x,Y0,'标普500',k) is not None for k in('本期','对比日预期'))),default=None)
        for s in S:
            for k in('本期','对比日预期'):
                a,b,c=G(d,Y1,s,k),G(d,Y2,s,k),G(own[d],Y0,s,k)
                if a is not None and b is not None: T[s,d,k]=(1+a)*(1+b)*(1+(c or 0))
    for s in S:
        q=None
        for d in among:
            if (s,d,'本期') not in T: continue
            if q is None: L[s,d]=1.0
            else:
                f=T[s,d,'本期']/T[s,q,'本期']; c,cq=T.get((s,d,'对比日预期')),T.get((s,q,'对比日预期'))
                if comp[q]==comp[d] and c and cq: f/=c/cq
                L[s,d]=L[s,q]*f
            q=d
    return L,T,comp,own
L,T,comp,own=chain(Y1,Y2,win); ws=wb['板块修正']; head(ws,'D4','最近一期'); head(ws,'G4','4周前'); head(ws,'J4','13周前'); dates(ws,8,60)
have=[d for d in win if (IT,d) in L]; start=next((d for d in win if G(d,Y2,'标普500') is not None or G(d,Y2,'标普500','对比日预期') is not None),None)
R0=have[-1] if have else None; R4,R13=(upto(back(R0,28),have),upto(back(R0,91),have)) if R0 else (None,None)       # the three issues used for gate 2
for c,w in(('B4',start),('E4',R0),('H4',R4),('K4',R13),('BD4',str(int(Y1[:4])-1)+'全年'),('BD7',str(int(Y1[:4])-1)+'全年增速\n取自哪一期')): eq(ws,c,w)
for i,s in enumerate(S):
    a,b,c,e=(COL(x+i) for x in(2,16,30,44)); [head(ws,x+'7',s) for x in(a,b,c,e)]
    eq(ws,b+'6',L.get((s,start)))
    for r,d in rows(8,60):
        eq(ws,a+str(r),chg(L.get((s,d)),L.get((s,start)))); eq(ws,b+str(r),L.get((s,d))); eq(ws,c+str(r),T.get((s,d,'本期'))); eq(ws,e+str(r),T.get((s,d,'对比日预期')))
t=[(r,d) for r,d in rows(8,60) if d and ('标普500',d) in L]
for r,d in rows(8,60):
    n=next((x-r for x,_ in t if x>r),0) if (r,d) in t else None
    eq(ws,f'AC{r}',d); eq(ws,f'AP{r}',n); eq(ws,f'AQ{r}',comp.get(d)); eq(ws,f'BD{r}',own.get(d))
has(ws,'AD5',str(int(Y1[:4])-2)+'年的多少倍')
rev=lambda s,a,b:chg(L.get((s,a)),L.get((s,b)))
# ------------------------------------------------------------------ 板块估值
PE=lambda d,s,k='本期':v(d,'远期市盈率',s,k)
ws=wb['板块估值']; head(ws,'A3','最近一期'); head(ws,'A4','5年均值'); dates(ws,8,60); P0=max((d for d in win if PE(d,IT)),default=None); eq(ws,'B3',P0)       # P0: the issue used for gate 3
for i,s in enumerate(S):
    a,b=COL(2+i),COL(16+i); head(ws,a+'7',s); head(ws,b+'7',s); eq(ws,a+'4',PE(P0,s,'5年均值')); eq(ws,a+'5',PE(P0,s,'10年均值'))
    for r,d in rows(8,60): eq(ws,a+str(r),PE(d,s)); eq(ws,b+str(r),chg(PE(d,s),PE(d,s,'5年均值')))
# ------------------------------------------------------------------ 总览, first table
ws=wb['总览']; qnow=wb['每周要点']['B5'].value
def status(q):
    share=max((m[q] for (d,ind,s,k),m in N.items() if ind=='已公布业绩公司占比' and q in m),default=0); return '已公布' if q<qnow else '预期' if not share else '已公布'+pct(share,0)
def ranked(val,mark=lambda x:pct(x)): t=sorted((s for s in E if val[s] is not None and val[S[0]] is not None and val[s]>val[S[0]]),key=lambda s:-val[s]); return '、'.join(s+mark(val[s]) for s in t)
over=lambda val:None if val[S[0]] is None else sum(val[s] is not None and val[s]>val[S[0]] for s in E)
if v(A,'股价（行业ETF）',S[0],'收盘价') is None: bad.append(('原始数据','issue '+A,None,'the closing prices of the index and the 11 ETFs (prices.json)'))
if price(base,S[0]) is None: bad.append((pa.title,'B14',base,'a day whose closing prices are stored'))
cols=dict(zip('BCDEGH',Q+[Y1,Y2])); g={c:{s:G(lastday(q,s),q,s) for s in S} for c,q in cols.items()}
etf={s:chg(v(A,'股价（行业ETF）',s,'收盘价'),price(base,s)) for s in S}; head(ws,'A9','板块'); head(ws,'A11','标普500'); head(ws,'A23','跑赢的板块数')
for c,q in cols.items(): eq(ws,c+'9',q); eq(ws,c+'23',over(g[c])); eq(ws,c+'10',status(q)) if c in 'BCDE' else None
for c in('G10','H10'):
    if ws[c].value not in('预期','已公布'): bad.append((ws.title,c,ws[c].value,'预期 or 已公布'))
    elif ws[c].value=='已公布' and (c=='H10' or qnow<=Y1[:4]+'Q4'): bad.append((ws.title,c,'已公布',f'预期: the results of {cols[c[0]]} are not complete (references/weekly.md, quarter and year changes)'))
if ws['G10'].value=='预期' and qnow>Y1[:4]+'Q4' and A[5:]>='03-20': notes.append(f'总览 G10 still says 预期, but the results of {Y1} are complete: write 已公布 (references/weekly.md, quarter and year changes).')
eq(ws,'J9',Y2+'\n跑赢吗'); eq(ws,'K10','从'+base[:10]+'起'); eq(ws,'K11',etf[S[0]]); seen[ws.title]|={'F%d'%r for r in range(11,23)}                 # column F: little pictures, no value
for i,s in enumerate(S):
    r=11+i; head(ws,f'A{r}',s); [eq(ws,f'{c}{r}',g[c][s]) for c in cols]
    if s!=S[0]:
        eq(ws,f'I{r}',sum(None not in(g[c][s],g[c][S[0]]) and g[c][s]>g[c][S[0]] for c in 'BCDE')); n=g['H']; eq(ws,f'J{r}','缺数据' if None in(n[s],n[S[0]]) else '跑赢' if n[s]>n[S[0]] else '没有'); eq(ws,f'K{r}',dif(etf[s],etf[S[0]],100))
eq(ws,'K23',sum(etf[s]>etf[S[0]] for s in E if None not in(etf[s],etf[S[0]])))
eq(ws,'A26',f'{Q[3]}盈利增速（{status(Q[3])}）'); eq(ws,'F26',f'{Y2}盈利增速（预期）'); eq(ws,'L26',f'{Y2}的盈利预测，过去13周上调或下调了多少')
# ------------------------------------------------------------------ 总览, the three gates
head(ws,'A45','板块'); head(ws,'A46','标普500'); eq(ws,'B45',Y2+'\n增速'); K={}; idx=g['H'][S[0]]; print('gates: revisions from',R0,'against',R4,'and',R13,'| P/E from',P0)
for i,s in enumerate(S):
    r=46+i; head(ws,f'A{r}',s); x,e4,e13,pe=g['H'][s],rev(s,R0,R4),rev(s,R0,R13),PE(P0,s); h5,h10=chg(pe,PE(P0,s,'5年均值')),chg(pe,PE(P0,s,'10年均值'))
    for c,w in zip('BDEGHI',(x,e4,e13,pe,h5,h10)): eq(ws,f'{c}{r}',w)
    if s==S[0]: k=('对照',)*4
    else:
        k1='缺数据' if None in(x,idx) else '通过' if x>idx else '未过'
        if None in(e4,e13): k2='缺数据'
        else: z=min(e13-flat,e4+flat); k2='通过' if z>=flat/2 else '存疑' if z>-flat/2 else '下修' if e13<-flat else '持平' if e13<flat else '放缓'
        o=[h>lim+1e-9 for h in(h5,h10) if h is not None]; k3='缺数据' if h5 is None else '通过' if not any(o) else '偏贵' if all(o) else '存疑'; k=(k1,k2,k3,[k1,k2,k3].count('通过')); K[s]=k[3]
        for c,w in zip('CFJK',k): eq(ws,f'{c}{r}',w)
    show=lambda x,n:'  -  ' if x is None else f'{100*x:+.{n}f}%'
    print('  ',s,show(x,1),k[0],show(e4,2),show(e13,2),k[1],pe,show(h5,1),show(h10,1),k[2],k[3])
EX='盈利增速（去掉英伟达和美光）'; X0=max((d for d in days if v(d,EX,per=Y2) is not None),default=None); x0=v(X0,EX,per=Y2)      # the three reference columns L to N: they do not count for the gates. X0: the last issue that gives the growth without the two companies
for c,t in(('L45','英伟达'),('M45','修正'),('N45','估值'),('O45','三关怎么判断')): head(ws,c,t)
eq(ws,'L46',x0)
for i,s in enumerate(E):
    r=47+i; x=g['H'][s]; h=lambda s:chg(PE(P0,s),PE(P0,s,'5年均值'))
    eq(ws,f'L{r}','缺数据' if None in(x,x0) else '通过' if x>x0 else '未过'); eq(ws,f'M{r}',dif(rev(s,R0,R13),rev(S[0],R0,R13),100)); eq(ws,f'N{r}',dif(h(s),h(S[0]),100))
has(ws,'O56',f'FactSet还没有给过{Y2}去掉这两家的增速' if X0 is None else f'去掉这两家后的增速取自{md(X0)}那期'+('' if X0==A else '，最新一期没有给')+'；')
print('reference: growth without NVIDIA and Micron',x0,'from',X0)
lost=Y1 if G(A,Y1,IT) is None and G(A,Y2,IT) is not None else Y2
eq(ws,'A58',('' if R0==A else f'{md(A)}那期没有{lost}的板块增速图，上面的增速和修正用的是{md(R0)}那期，4周和13周也从那一期往前算。')+('' if P0==A else f'{md(A)}那期没有板块市盈率图，上面的市盈率用的是{md(P0)}那期。') or None)
if R0!=A or P0!=A: notes.append('the latest issue lacks a chart, the gates use an older issue. The Sheet says so in 总览 A58; say it in the report and in the message too.')
if R0 and R13 is None: bad.append((ws.title,'E47','no 13-week revision',f'a number: the issues give {Y1} and {Y2} together for less than 13 weeks, so 参数和说明 B10 and B11 were moved on too early'))
for q in Q[2:]:
    if len(days)>1 and lastday(q)==days[-2]: notes.append(f'the latest issue has no growth of {q} by sector, the issue before still had it. 总览 shows the older numbers. Did FactSet leave out the chart, or was it not read?')
for c,x,w in(('O48',flat,'变化不到{}%算没有变化'),('O51',lim,'现在的界线是{}%')): has(ws,c,w.format(f'{round(x*100,2):g}'))
names=lambda t:'、'.join(t) or '没有'; q4,yr=g['E'],g['H']
eq(ws,'A3',f'当前季度（{Q[3]}，{status(Q[3])}）：标普500盈利增长{pct(q4[S[0]])}，跑赢它的有{ranked(q4) or "0个板块"}。'); eq(ws,'A4',f'下一年（{Y2}，预期）：标普500盈利增长{pct(yr[S[0]])}，跑赢它的有{ranked(yr) or "0个板块"}。')
won={s:sum(None not in(g[c][s],g[c][S[0]]) and g[c][s]>g[c][S[0]] for c in 'BCDE') for s in E}
eq(ws,'A5',f'四个季度全部跑赢：{names([s for s in E if won[s]==4])}。跑赢三个季度：{names([s for s in E if won[s]==3])}。三关都明确通过：{names([s for s in E if K[s]==3])}。')
for c,w in(('A2',f'数据截至{A}的FactSet Earnings Insight，过去{months}个月共{len(win)}期。'),('A6',f'板块ETF跑赢标普500的（从{base[:10]}起）：{names([s for s in E if None not in(etf[s],etf[S[0]]) and etf[s]>etf[S[0]]])}。')): has(ws,c,w,True)
# ------------------------------------------------------------------ 总览, 大盘水位; the same measures by issue on the tab 大盘
close=lambda d:v(d,'收盘价'); eps=lambda d,y:v(d,'自下而上每股盈利',per=y); bond=lambda d:v(d,'10年期美债收益率','市场')
def guide(d): a,b=v(d,'全年业绩指引公司数',kind='负面'),v(d,'全年业绩指引公司数',kind='正面'); return None if None in(a,b) or a+b==0 else a/(a+b)
def wide(d,y): return over({s:G(d,y,s) for s in S})
gap=lambda d:None if not PE(d,S[0]) or bond(d) is None else (1/PE(d,S[0])-bond(d))*100
LINES=[('收盘价',close,'r'),('远期市盈率',lambda d:PE(d,S[0]),'r'),('按当年盈利',lambda d:div(close(d),eps(d,Y1)),'r'),('按次年盈利',lambda d:div(close(d),eps(d,Y2)),'r'),('盈利收益率',gap,'d'),('10年期美债',bond,'p'),
       ('当年盈利增速',lambda d:G(d,Y1,S[0]),'p'),('次年盈利增速',lambda d:G(d,Y2,S[0]),'p'),('次年每股盈利',lambda d:eps(d,Y2),'r'),('全年指引',guide,'p'),('次年增速高于',lambda d:wide(d,Y2),'d')]
move=dict(r=chg,d=dif,p=lambda a,b:dif(a,b,100)); head(ws,'A60','指标'); head(ws,'A72','起点')
for c,t,d in(('C','最新',A),('D','4周前',B4w),('E','13周前',B13w),('F','起点',start)): eq(ws,c+'60',f'{t}\n{md(d)}' if d else ws[c+'60'].value)
for i,(t,fn,how) in enumerate(LINES):
    r=61+i; head(ws,f'A{r}',t); x=[fn(d) for d in(A,B4w,B13w,start)]; [eq(ws,f'{c}{r}',w) for c,w in zip('CDEF',x)]; eq(ws,f'G{r}',move[how](x[0],x[3]))
eq(ws,'H62',PE(A,S[0],'5年均值')); eq(ws,'I62',PE(A,S[0],'10年均值'))
ws=wb['大盘']; dates(ws,35,87); eq(ws,'I34',Y1+'增速'); eq(ws,'J34',Y2+'增速')
for c,t in zip('BCDEFGHKLMNOPQR',('收盘价','远期市盈率','5年均值','10年均值','过去12个月','美债','盈利收益率','当年','次年','按当年','按次年','全年指引','次年增速','收盘价指数','次年盈利指数')): head(ws,c+'34',t)
for r,d in rows(35,87):
    e1,e2=eps(d,Y1),eps(d,Y2)
    for c,w in zip('BCDEFGHIJKLMNOPQR',(close(d),PE(d,S[0]),PE(d,S[0],'5年均值'),PE(d,S[0],'10年均值'),v(d,'过去12个月市盈率'),bond(d),gap(d) if d else None,G(d,Y1,S[0]),G(d,Y2,S[0]),e1,e2,div(close(d),e1),div(close(d),e2),guide(d),wide(d,Y2) if d else None,
        div(close(d),close(start)/100) if close(start) else None,div(e2,eps(start,Y2)/100) if eps(start,Y2) else None)): eq(ws,f'{c}{r}',w)
# ------------------------------------------------------------------ 财报季
beat=lambda a,b:None if None in(a,b) else '跑赢' if a>b else '没有'
ws=wb['财报季']; end=ws.max_row; once=next((r for r in range(40,70) if ws.cell(r,1).value=='期间' and ws.cell(r,2).value=='板块'),None) or stop('财报季: the list 一次性因素 is not where it should be')
LIST=[(ws.cell(r,1).value,ws.cell(r,2).value,ws.cell(r,3).value,ws.cell(r,5).value) for r in range(once+1,end+1) if ws.cell(r,1).value]
for q,s,_,_ in LIST:
    if s not in S or not re.fullmatch(r'20\d\d(Q[1-4]|全年)',str(q)): bad.append((ws.title,'list',(q,s),'a period like 2030Q4 and one of the 12 names'))
done_=max((q for (d,ind,s,k),m in N.items() if ind=='已公布业绩公司占比' for q,x in m.items() if x>=.7),default='')      # the last quarter for which most companies have reported
if str(ws['B4'].value)<done_: notes.append(f'财报季 B4 still shows {ws["B4"].value}, although most companies have reported {done_}: put {done_} into B4 and the quarter before into B20 (references/weekly.md, quarter and year changes), unless the user chose them.')
elif str(ws['B4'].value)>done_: notes.append(f'财报季 B4 shows {ws["B4"].value}, but {done_} is the last quarter for which at least 70% of the companies have reported: change B4 and B20 later (references/weekly.md, quarter and year changes), unless the user chose them.')
for t in(4,20):
    q=ws.cell(t,2).value; d=lastday(q); eq(ws,f'D{t}',d); head(ws,f'A{t+2}','标普500'); a0,e0=G(d,q,S[0]),G(d,q,S[0],'对比日预期')
    for i,s in enumerate(S):
        r=t+2+i; head(ws,f'A{r}',s); a,e=G(d,q,s),G(d,q,s,'对比日预期'); n1,n0=v(d,'净利率',s,'本期',q),v(d,'净利率',s,'去年同期',q)
        for c,w in zip('BDFGHIJKL',(a,e,dif(a,e,100),v(d,'营收增速',s,'本期',q),v(d,'盈利超预期幅度',s,'本期',q),v(d,'盈利超预期公司占比',s,'高于预期',q),n1,n0,dif(n1,n0,100))): eq(ws,f'{c}{r}',w)
        if s!=S[0]: eq(ws,f'C{r}',beat(a,a0)); eq(ws,f'E{r}',beat(e,e0)); eq(ws,f'M{r}','、'.join(x[2] for x in LIST if x[:2]==(q,s)) or None)
r=next((r for r in range(30,once) if ws.cell(r,1).value=='期间' and ws.cell(r,2).value=='七巨头'),None) or stop('财报季: the table 七巨头 is not where it should be')
while ws.cell(r+1,1).value and '清单' not in str(ws.cell(r+1,1).value):
    r+=1; q=ws.cell(r,1).value; d=lastday(q,'七巨头','盈利增速（七巨头对比）'); a,b=(v(d,'盈利增速（七巨头对比）',s,'本期',q) for s in('七巨头','其余493家'))
    for c,w in zip('BCDEF',(a,b,dif(a,b,100),G(d,q,S[0]),d)): eq(ws,f'{c}{r}',w)
# ------------------------------------------------------------------ 单个板块
ws=wb['单个板块']; one=ws['B4'].value; head(ws,'A7','期间'); head(ws,'A17','期间'); head(ws,'A32','报告日期'); eq(ws,'C7',one); dates(ws,33,85)
if one not in E: stop(f'单个板块 B4 is not a sector: {one}')
for r,q,t in zip(range(8,14),Q+[Y1,Y2],[status(q) for q in Q]+[wb['总览'][c].value for c in('G10','H10')]):
    d=lastday(q,one); a,b,e=G(d,q,one),G(d,q,S[0]),G(d,q,one,'对比日预期')
    for c,w in zip('ABCDEFGHI',(q,t,a,b,dif(a,b,100),beat(a,b),e,dif(a,e,100),d)): eq(ws,f'{c}{r}',w)
mine=[(x[0],x[2],x[3]) for x in LIST if x[1]==one] or [('没有',None,'报告没有提到影响这个板块的一次性因素。')]
for i,x in enumerate(mine): [eq(ws,f'{c}{18+i}',w,spill=True) for c,w in zip('ABC',x)]
for s in E:
    n=sum(x[1]==s for x in LIST)
    if n>13: bad.append(('财报季','list',f'{n} items for {s}','at most 13: 单个板块 has room for rows 18 to 30, with more it shows #REF!. Take out the oldest item, or insert rows above row 31 there and adapt this program'))
for c,w in zip('BCDE',(f'{one} {Q[3]}',f'标普500 {Q[3]}',f'{one} {Y2}',f'标普500 {Y2}')): eq(ws,c+'32',w)
for r,d in rows(33,85):
    for c,w in zip('BCDEFG',(G(d,Q[3],one),G(d,Q[3],S[0]),G(d,Y2,one),G(d,Y2,S[0]),PE(d,one),PE(d,one,'5年均值'))): eq(ws,f'{c}{r}',w)
# ------------------------------------------------------------------ yearly tabs
def yearly(ws):
    head(ws,'A7','年份'); y=int(ws['B7'].value); Y,Z=f'{y}全年',f'{y+1}全年'; run=ws['F10'].value=='最新'; eq(ws,'A1',f'{y}年到目前为止' if run else f'{y}年全年回顾'); END='最新' if run else '年末'                 # the tab of a running year speaks of the newest issue instead of the end of the year (new_year.py)
    after=lambda m,among=days:min((d for d in among if d>=f'{y}-{m:02d}-01'),default=None); until=lambda among=days:max((d for d in among if d<=f'{y}-12-31'),default=None)
    withZ=[d for d in days if G(d,Z,S[0]) is not None or G(d,Z,S[0],'对比日预期') is not None]
    D1=[after(m) for m in(1,4,7,10)]+[until()]; D2=[after(m,withZ) for m in(1,4,7,10)]+[until(withZ)]
    def block(top,D,Y):                                 # growth of year Y at five dates, with the change and who beats the index
        head(ws,f'A{top}','取自哪一期'); val={c:{s:G(d,Y,s) for s in S} for c,d in zip('BCDEF',D)}; head(ws,f'A{top+13}','跑赢的板块数')
        for c,d in zip('BCDEF',D): eq(ws,f'{c}{top}',d); eq(ws,f'{c}{top+13}',over(val[c]))
        for i,s in enumerate(S):
            r=top+1+i; head(ws,f'A{r}',s); [eq(ws,f'{c}{r}',val[c][s]) for c in 'BCDEF']; eq(ws,f'G{r}',dif(val['F'][s],val['B'][s],100))
            if s!=S[0]: h,j=beat(val['B'][s],val['B'][S[0]]),beat(val['F'][s],val['F'][S[0]]); eq(ws,f'H{r}',h); eq(ws,f'I{r}',j); eq(ws,f'J{r}',None if None in(h,j) else {('跑赢','跑赢'):'两次都在',('跑赢','没有'):'掉出',('没有','跑赢'):'新进'}.get((h,j)))
        return val
    a=block(11,D1,Y); b=block(69,D2,Z)
    head(ws,'A48','季度'); head(ws,'A50','取自哪一期'); head(ws,'A51','标普500'); head(ws,'A63','跑赢的板块数'); head(ws,'A64','其中季末时'); QS=[f'{y-1}Q4']+[f'{y}Q{n}' for n in range(1,5)]; res={}
    for (c,k),q in zip(('BC','DE','FG','HI','JK'),QS):
        d=lastday(q); res[c]=e={s:G(d,q,s,'对比日预期') for s in S}; res[k]=x={s:G(d,q,s) for s in S}; eq(ws,c+'48',q); eq(ws,c+'50',d); eq(ws,k+'50',d)
        for i,s in enumerate(S): eq(ws,f'{c}{51+i}',e[s]); eq(ws,f'{k}{51+i}',x[s])
        eq(ws,c+'63',over(e)); eq(ws,k+'63',over(x)); eq(ws,k+'64',None if None in(e[S[0]],x[S[0]]) else sum(e[s]>e[S[0]] and x[s]>x[S[0]] for s in E))
    for c,k,q,m,end,prev in(('D','E',QS[1],3,'03-31','12月31日'),('F','G',QS[2],6,'06-30','3月31日'),('H','I',QS[3],9,'09-30','6月30日'),('J','K',QS[4],12,'12-31','9月30日')):       # headings: an estimate, partly reported, or the result (75 days after the first day of the quarter's last month)
        d=lastday(q); early=d is not None and d<=f'{y}-{end}'; part=d is not None and d<(datetime.date(y,m,1)+datetime.timedelta(75)).isoformat()
        if d is None: eq(ws,c+'49','还没有给'); eq(ws,k+'49','还没有给'); continue                    # headings written by new_year.py
        eq(ws,c+'49',prev+'\n的预期' if early else '季末时\n的预期'); eq(ws,k+'49',(END if m==12 else '最新')+'\n的预期' if early else '到目前\n（含预期）' if part else '结果')
    for i,s in enumerate(E): eq(ws,f'K{13+i}',sum(None not in(res[k][s],res[k][S[0]]) and res[k][s]>res[k][S[0]] for k in 'EGIK'))
    LY=chain(Y,Z,[d for d in days if d[:4]==str(y)])[0]; fix=0; M={}
    for i,s in enumerate(S):
        M[s]=chg(LY.get((s,D2[4])),LY.get((s,D2[0]))); r=70+i; got=ws[f'K{r}'].value; seen[ws.title].add(f'K{r}')       # exact, or the number written into the formula (three decimals) once the window has moved on
        if M[s] is None or not isinstance(got,(int,float)) or abs(got-M[s])>5.1e-4: bad.append((ws.title,f'K{r}',got,M[s]))
        else: fix+=abs(got-M[s])>1e-8
    head(ws,'A106','板块'); head(ws,'A108','标普500'); closing=f'{y}-12-31收盘'; done=price(closing,S[0]) is not None; F1=D1[4]
    p=lambda s:chg(price(closing,s) if done else v(F1,'股价（行业ETF）',s,'收盘价'),price(f'{y-1}-12-31收盘',s)); last=next((k for k in N.get((F1,'股价（行业ETF）',S[0],'收盘价'),{})),'0000-00-00')
    eq(ws,'B107','到12月31日' if done else '到'+md(last)); eq(ws,'F107',D1[0]); eq(ws,'G107',F1); eq(ws,'I107',F1)
    for i,s in enumerate(S):
        r=108+i; head(ws,f'A{r}',s); f0,f1,f5=PE(D1[0],s),PE(F1,s),PE(F1,s,'5年均值'); eq(ws,f'K{r}',ws[f'K{70+i}'].value)
        for c,w in zip('BCFGHIJ',(p(s),dif(p(s),p(S[0]),100),f0,f1,chg(f1,f0),f5,chg(f1,f5))): eq(ws,c+str(r),w) if (c,s)!=('C',S[0]) else None
    head(ws,'A124','指标')
    for c,t,d in zip('CDEFG',('年初','4月初','7月初','10月初',END),D1): eq(ws,c+'124',t+'\n'+md(d) if d else ws[c+'124'].value)
    for i,(t,fn,how) in enumerate([('收盘价',close,'r'),('远期市盈率',lambda d:PE(d,S[0]),'r'),('10年期',bond,'p'),('当年每股盈利',lambda d:eps(d,Y),'r'),('次年每股盈利',lambda d:eps(d,Z),'r'),('当年盈利增速',lambda d:G(d,Y,S[0]),'p'),('次年盈利增速',lambda d:G(d,Z,S[0]),'p'),('全年指引',guide,'p')]):
        r=125+i; head(ws,f'A{r}',t); x=[fn(d) for d in D1]; [eq(ws,f'{c}{r}',w) for c,w in zip('CDEFG',x)]; eq(ws,f'H{r}',move[how](x[4],x[0]))
    text=lambda Y,z:f'{Y}：标普500盈利预计增长{pct(z["F"][S[0]])}，年初的预期是{pct(z["B"][S[0]])}。{"按最新一期，" if run else "年末"}跑赢它的有{ranked(z["F"]) or "0个板块"}。年初预期会跑赢的是{ranked(z["B"],lambda x:"") or "0个板块"}。'
    eq(ws,'A3',text(Y,a)); eq(ws,'A4',text(Z,b)); fin=[(c,k) for (c,k),q,m in zip(('DE','FG','HI','JK'),QS[1:],(3,6,9,12)) if lastday(q) and lastday(q)>=(datetime.date(y,m,1)+datetime.timedelta(75)).isoformat()]
    ex=sum(over(res[c]) for c,k in fin); hit=sum(sum(res[c][s]>res[c][S[0]] and res[k][s]>res[k][S[0]] for s in E) for c,k in fin); w=sum(over(res[k]) for c,k in fin)
    eq(ws,'A5',f'已公布的{len(fin)}个季度分开数：季末时预期会跑赢的板块一共{ex}个，真的跑赢的有{hit}个；另外有{w-hit}个跑赢，是季末时没有预期到的。' if fin else '这一年还没有公布完的季度。')
    m0,p0,f0,f1=ws['K70'].value,p(S[0]),PE(D1[0],S[0]),PE(F1,S[0]); seen[ws.title].add('A2')
    if None not in(m0,p0,f0,f1): eq(ws,'A6',f'{"年初以来，" if run else ""}分析师把{y+1}年的盈利预测{"" if run else "全年"}{"上调" if m0>=0 else "下调"}了{pct(abs(m0))}，标普500指数{"涨" if p0>=0 else "跌"}了{pct(abs(p0))}，远期市盈率从{rnd(f0,1)}倍{"升到" if f1>=f0 else "降到"}{rnd(f1,1)}倍。')
    if not str(ws['A2'].value).startswith(f'对比{md(D1[0])}和{md(F1)}两期报告。'): bad.append((ws.title,'A2',ws['A2'].value,f'对比{md(D1[0])}和{md(F1)}两期报告。…'))
    print(f'{ws.title}: revision over the year {pct(M[S[0]])}'+(f', {fix} of 12 are the numbers written into the formulas' if fix else ''))
    return D1
YEARLY=[t for t in wb.sheetnames if re.fullmatch(r'20\d\d全年',t)]
for t in YEARLY: yearly(wb[t])
# ------------------------------------------------------------------ 图表数据
ws=wb['图表数据']; head(ws,'A4','板块'); head(ws,'AF4','季度'); spill=dict(spill=True)
def sorted_block(c0,val,what,names,signed=False):
    """a table sorted from high to low, split into columns for the colours of the chart, with the label"""
    c=[COL(NUM(c0)+i) for i in range(6)]; eq(ws,c[0]+'3',what); t=sorted((s for s in names if val[s] is not None),key=lambda s:-val[s]); ref=val.get(S[0])
    for i,s in enumerate(t):
        r=5+i; x=val[s]; eq(ws,c[0]+str(r),s,**spill); eq(ws,c[1]+str(r),x,**spill)
        if signed: split=(x if x>=0 else None,x if x<0 else None); lab='0.0%' if abs(x)<.0005 else ('+' if x>=0 else '')+pct(x)
        else: split=(x if s!=S[0] and x>ref else None,x if s==S[0] else None,x if s!=S[0] and x<=ref else None); lab=pct(x,0)
        for k,w in zip(c[2:],split): eq(ws,k+str(r),w)
        eq(ws,c[2+len(split)]+str(r),f'{s}\xa0{lab}')
    seen[ws.title]|={f'{k}{r}' for k in c[:3+(2 if signed else 3)] for r in range(5+len(t),17)}
sorted_block('A',g['E'],Q[3]+'盈利增速',S); sorted_block('G',g['H'],Y2+'盈利增速',S); sorted_block('M',{s:rev(s,R0,R13) for s in S},Y2+'盈利预测，过去13周',E,True)
q=Q[0]
for r in range(5,13):
    x=G(lastday(q,S[0]),q,S[0]); told=q<qnow
    for c,w in zip('STUVW',(q,x,x if told else None,None if told else x,q+' '+('没有给' if x is None else pct(x)))): eq(ws,f'{c}{r}',w)
    q=nextq(q)
own={c.column:c.value[:4] for c in ws[3] if re.fullmatch(r'20\d\d全年盈利增速，每一期的预测',str(c.value))}                       # one block of six columns for every yearly tab
if NUM('Y') not in own or sorted(own.values())!=sorted(t[:4] for t in YEARLY): stop(f'图表数据 row 3 has chart data for the years {sorted(own.values())}, the yearly tabs are {YEARLY}')
for k,yy in own.items():
    seen[ws.title].add(COL(k)+'3'); x=[d for d in days if d[:4]==yy]
    for i,r in enumerate(range(5,58)):
        d=x[i] if i<len(x) else None; eq(ws,f'{COL(k)}{r}',d,**spill)
        for c in range(k+1,k+6): eq(ws,f'{COL(c)}{r}',G(d,yy+'全年',ws.cell(4,c).value))
periods={p for (d,ind,s,k),m in N.items() if (ind,s,k)==('盈利增速',IT,'本期') for p in m}; ends={p for (d,ind,s,k),m in N.items() if (ind,s)==('股价（行业ETF）',IT) for p in m if re.search(r'-(03|06|09|12)-(2[89]|3[01])收盘',p)}
for c,x in(('AF',sorted(p for p in periods if 'Q' in p)),('AG',sorted(periods,reverse=True)),('AH',sorted(ends))): [eq(ws,f'{c}{r}',x[i] if i<len(x) else None,**spill) for i,r in enumerate(range(5,61))]
# ------------------------------------------------------------------ 每周要点: figures, lists, links
ws=wb['每周要点']; wl=wf['每周要点']; head(ws,'A4','报告日期'); got=[]; eq(ws,'E4',f'标普500增速\n（{Y2}）'); eq(ws,'F4',f'高于标普500的板块\n（{Y2}，从高到低）')
for r in range(5,ws.max_row+1):
    d=ws.cell(r,1).value
    if not d: continue
    d=iso(d); got.append(d); q=ws.cell(r,2).value
    if q!=quarter(d): bad.append((ws.title,f'B{r}',q,quarter(d)+', the quarter whose results this issue is about: 已公布 and 预期 in 总览 depend on it'))
    for c,k,per,none_given in(('C','D',q,None),('E','F',Y2,'这一期没有给')):
        val={s:G(d,per,s) for s in S}; eq(ws,f'{c}{r}',val[S[0]]); eq(ws,f'{k}{r}',none_given if val[S[0]] is None else ranked(val,lambda x:'') or '没有')
    for c in(7,8,9):
        if none(ws.cell(r,c).value): bad.append((ws.title,f'{COL(c)}{r}',None,'a text written by hand'))
    link=wl.cell(r,10).hyperlink
    if d not in FILE: bad.append((ws.title,f'J{r}',d,'no line in files.json for this issue'))
    elif not link or FILE[d] not in link.target: bad.append((ws.title,f'J{r}',link and link.target,'link to the PDF '+FILE[d]))
if got!=days[::-1]: bad.append((ws.title,'A5:A',sorted(set(days)^set(got)) or 'order','one row for every issue, newest first'))
# ------------------------------------------------------------------ result
order=lambda c:(NUM(re.match('[A-Z]+',c)[0]),int(re.search(r'\d+',c)[0])); total=0
for x in wf:
    if x.title=='原始数据': continue
    fs={c.coordinate for row in x.iter_rows() for c in row if formula(c)}; rest=sorted(fs-seen[x.title],key=order); total+=len(fs)
    print(f'{x.title}: {len(fs)} formulas, {len(fs&seen[x.title])} checked, {sum(b[0]==x.title for b in bad)} differences'+(f'; not checked: {" ".join(rest[:12])}{" …" if len(rest)>12 else ""}' if rest else ''))
KNOWN='总览 单个板块 每周要点 财报季 板块增速 板块修正 板块估值 大盘 原始数据 图表数据 参数和说明'.split()
for x in wb.sheetnames:
    if x not in KNOWN and x not in YEARLY: bad.append((x,'tab','is in the Sheet','no such tab: delete it if it is the temporary tab of an update'))
for t in sorted({t for t,c in gone}): x=[c for a,c in gone if a==t]; bad.append((t,x[0]+(f' and {len(x)-1} more' if len(x)>1 else ''),'an empty cell','a formula, although it shows nothing at present: copy it from the row above'))
bad+=[(t,c,f'{x!r} typed in','a formula. The number may be right today, but it will not change with the next issue') for t,c,x in typed]
for x in notes: print('NOTE:',x)
for t,c,x,w in bad[:60]: print(f'DIFFERENT {t}!{c}: shows {x!r}, should be {w!r}')
if len(bad)>60: print('…',len(bad)-60,'more')
print('all assertions passed' if not bad else f'NOT OK: {len(bad)} cells differ'); sys.exit(bool(bad))
