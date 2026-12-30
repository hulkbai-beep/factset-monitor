"""Read one FactSet Earnings Insight PDF into rows for the tab 原始数据 of the tracking Sheet.

  python3 issue.py <report.pdf> <YYYY-MM-DD> <work dir> [--px YYYY-MM-DD --y10 4.00] [--mag 2031Q4=11.0,9.0 ...]
  --px and --y10: the trading day before the report and the 10-year Treasury yield of that day in percent
  --mag: growth of the seven large companies, then of the other 493, when the topic of the week gives them; several periods one after the other: --mag 2031Q3=10.0,8.0 2031Q4=11.0,9.0 2032全年=12.0,10.0

Empties what an earlier run left in <work dir>, then writes clean.txt (report text by page), rows.json (报告日期,指标,期间,板块,口径,数值,单位,出处), problems.txt and, when a
picture is not in the dictionary, unknown.png + unknown.pkl. Look at unknown.png, then teach the dictionary:
  python3 issue.py --learn <work dir> '{"g0":"12.","t1":["eps_growth","Q1 2031"],"r0":"31-Dec","h2":"Energy"}'
and run the first command again. The letter of a tag says what the picture is:
  g = digits of a table or a bar label, exactly as printed ("12." when the point sticks to the digits); e = digits on the two bottom-up EPS charts
  h = column header and n = sector name, both as in CN below ("Energy"); r = row label ("31-Dec", "Today", "Fwd P/E", "Q131")
  t = chart title as [type, period]. Types that are read: eps_growth, rev_growth, guid_pct (period "Q1 2031", "CY2032"; guid_pct of the fiscal year "FY"), surprise_eps, surprise_rev,
      beat_eps, beat_rev, margin (period "Q1 2031"), fwd_pe, cy_eps, q_eps (period ""). Charts with any other title are skipped. Names used for those so far: guid_n, geo_total, geo_sector,
      surprise_vs_price, surprise_price_bins, top10_surprise, bottom10_surprise, eps_growth_geo, rev_growth_geo, margin_dir, cy_eps_line, q_eps_line, fwd_eps_vs_price, ratings, target_vs_close;
      a chart that FactSet did not print before gets a new name.
Compare a title with the page of the PDF before teaching it: a wrong period puts all numbers of the chart under another quarter.
FactSet's charts are pictures; numbers are read by matching the exact glyph pictures, then checked against bar heights and the text."""
import sys,os,re,json,pickle,subprocess,collections,shutil,datetime
import numpy as np
from PIL import Image,ImageDraw
from paths import WORK,load
DICT=os.path.join(WORK,'glyphs.pkl')      # learned by you from your own PDFs with --learn; not part of this repository
CN={'S&P 500':'标普500','Information Technology':'信息技术','Communication Services':'通信服务','Consumer Discretionary':'可选消费','Consumer Staples':'必需消费','Health Care':'医疗保健','Financials':'金融','Industrials':'工业','Energy':'能源','Materials':'原材料','Real Estate':'房地产','Utilities':'公用事业'}
MON={'31-Mar':'3月31日','30-Jun':'6月30日','30-Sep':'9月30日','31-Dec':'12月31日'}
MONL={'March 31':'3月31日','June 30':'6月30日','September 30':'9月30日','December 31':'12月31日'}
# Final EPS values that stay on the two EPS charts, read off the charts by you: {"2030":..,"2030Q4":..}. One of them is enough to know which bar is which year or quarter.
# The quarterly chart shows 12 quarters and moves on every quarter: add newer final values before the old ones leave it.
KNOWN_EPS=load('known_eps.json',{})

# ---------- pictures
def gray(a): return a.sum(axis=2)//3
def is_line(v): return (v>90)&(v<190)
def table(a):
    g=gray(a); H,W=g.shape; full=[y for y in range(H-4) if np.mean(is_line(g[y,80:W-20]))>0.97 and y<H-3]; ys=[]
    for y in reversed(full):
        if not ys: ys.append(y); continue
        gap=ys[-1]-y
        if 14<=gap<=22: ys.append(y)
        elif 27<=gap<=37: ys.append(y); break
        else: break
    ys=ys[::-1]
    if len(ys)<3: return None
    band=g[ys[0]+2:ys[1]-1]; xm=[]
    for x in range(W):
        if np.mean(is_line(band[:,x]))>0.95 and 1<x<W-3 and (not xm or x-xm[-1]>3): xm.append(x)
    return xm,ys
def comps4(g,thr=250):
    ink=g<thr; H,W=ink.shape; seen=np.zeros_like(ink); out=[]
    for x in range(W):
        for y in range(H):
            if ink[y,x] and not seen[y,x]:
                st=[(y,x)]; seen[y,x]=True; pts=[]
                while st:
                    cy,cx=st.pop(); pts.append((cy,cx))
                    for ny,nx in ((cy-1,cx),(cy+1,cx),(cy,cx-1),(cy,cx+1)):
                        if 0<=ny<H and 0<=nx<W and ink[ny,nx] and not seen[ny,nx]: seen[ny,nx]=True; st.append((ny,nx))
                ys=[p[0] for p in pts]; xs=[p[1] for p in pts]; y0,y1,x0,x1=min(ys),max(ys),min(xs),max(xs)
                b=np.full((y1-y0+1,x1-x0+1),255,dtype=np.uint8)
                for p in pts: b[p[0]-y0,p[1]-x0]=g[p]
                out.append((x0,x1,y0,y1,b))
    return sorted(out,key=lambda t:t[0])
def crop(p):
    ink=p<250; ys=np.where(ink.any(1))[0]; xs=np.where(ink.any(0))[0]
    if len(ys)==0: return None
    q=p[ys[0]:ys[-1]+1,xs[0]:xs[-1]+1].astype(np.uint8); return (q.shape,q.tobytes())
def dark(a): return (abs(a[...,0]-26)<14)&(abs(a[...,1]-41)<14)&(abs(a[...,2]-83)<16)
COL={'dark':dark,'light':lambda a:(abs(a[...,0]-a[...,1])<4)&(abs(a[...,1]-a[...,2])<4)&(a[...,0]>=219)&(a[...,0]<=232),
     'blue':lambda a:(a[...,0]<30)&(abs(a[...,1]-174)<14)&(a[...,2]>225),'green':lambda a:(abs(a[...,0]-154)<14)&(abs(a[...,1]-203)<14)&(abs(a[...,2]-60)<18)}

def dictionary(): return pickle.load(open(DICT,'rb')) if os.path.exists(DICT) else {'glyph':{},'header':{},'row':{},'title':{},'name':{},'eps':[]}
class Reader:
    def __init__(s): s.D=dictionary(); s.unk=collections.OrderedDict(); s.prob=[]
    def look(s,kind,key,where):
        tab={'g':'glyph','h':'header','r':'row','t':'title','n':'name'}[kind]
        if key is None: return None
        if key in s.D[tab]: return s.D[tab][key]
        s.unk.setdefault((kind,key),where); return None
    def digits(s,p,where):
        out=''
        for (x0,x1,y0,y1,b) in comps4(p):
            v=s.look('g',(b.shape,b.tobytes()),where); out+='?' if v is None else v
        return out
def num(t):
    try: return float(t.rstrip('%'))
    except ValueError: return None

def per(p):
    p=p.replace('CY ','CY')
    return p[2:]+'全年' if p.startswith('CY') else p[3:]+p[:2] if p.startswith('Q') else p

# ---------- text
N=r'([-+]?\d[\d,]*\.?\d*)'
TWO=rf"these two companies were excluded, the (?:estimated|blended|projected)[^%]{{0,60}}earnings growth rate for the S&P 500 for (CY \d{{4}}) would \w+ to {N}%"      # the growth of the index for a full year without NVIDIA and Micron
P={'score_n':(rf"For (Q\d \d{{4}}) \(with (\d+) S&P 500 compan\w+ reporting actual results\), (\d+) S&P 500 compan\w+ ha\w+ reported a positive EPS surprise and (\d+) S&P 500 compan\w+ ha\w+ reported a positive revenue",['q','n','beat_eps_n','beat_rev_n']),
 'score':(rf"For (Q\d \d{{4}}) \(with ([^)]*?) (?:of )?(?:the )?S&P 500 companies reporting actual results\), {N}% of S&P 500 companies ha\w+ reported a positive EPS surprise and {N}% of S&P 500 companies ha\w+ reported a positive revenue",['q','reported','beat_eps','beat_rev']),
 'growth':(rf"Earnings Growth: For (Q\d \d{{4}}), the (\w+) \(year-over-year\) (?:earnings )?growth rate for the S&P 500 is {N}%",['q','type','eps_g']),
 'start':(rf"Earnings Revisions: On (\w+ \d+), the estimated \(year-over-year\) earnings growth rate for the S&P 500 for (Q\d \d{{4}}) was (?:also )?{N}%",['start_day','q','eps_g_start']),
 'guid':(rf"Earnings Guidance: For (Q\d \d{{4}}), (\w+) S&P 500 compan\w+ ha\w+ issued negative EPS guidance and (\w+) S&P 500 compan\w+ ha\w+ issued positive",['q','neg','pos']),
 'val':(rf"Valuation: The forward 12-month P/E ratio for the S&P 500 is {N}\. This P/E ratio is (\w+(?: \w+)?) the 5-year average \({N}\) (?:and|but) (?:is )?(\w+(?: \w+)?) the 10-year average \({N}\)",['pe','r5','pe5','r10','pe10']),
 'rev':(rf"The (?:blended|estimated)?,? ?\(?(?:year-over-year\) )?revenue growth rate for (Q\d \d{{4}}) is {N}%",['q','rev_g']),
 'margin':(rf"(?:blended|estimated)? ?\(?net profit margin for the S&P 500 for (Q\d \d{{4}}) is {N}%",['q','npm']),
 'margin_ctx':(rf"net profit margin for the S&P 500 for Q\d \d{{4}} is [\d.]+%, which is (.*?)\. (?:If|At|This|In|On|Note)",['ctx']),
 'surp_e':(rf"companies (?:are reporting|have reported|reported) earnings that are {N}% above expectations\. This surprise percentage is (.*?)\. (?:Hist|If|At|The)",['surp_eps','ctx']),
 'surp_r':(rf"companies (?:are reporting|have reported|reported) revenues that are {N}% above expectations\. This surprise percentage is (.*?)\. (?:Hist|If|At|The)",['surp_rev','ctx']),
 'pos':(rf"positive earnings surprises for (Q\d \d{{4}}) (?:have seen|saw) an average ((?:change in price|price (?:increase|decrease|change)) of {N}%.*?5-year average price \w+ of {N}%)",['q','_t','pos_px','pos_px5']),
 'negp':(rf"negative earnings surprises for (Q\d \d{{4}}) (?:have seen|saw) an average ((?:change in price|price (?:increase|decrease|change)) of {N}%.*?5-year average price \w+ of {N}%)",['q','_t','neg_px','neg_px5']),
 'fyg':(rf"At this point in time, (\d+) companies in the index have issued EPS guidance for the current (?:\(unreported\) )?fiscal year.*?(\d+) have issued negative EPS guidance and (\d+) have issued positive",['n','neg','pos']),
 'since':(rf"Since the end of the \w+ quarter \((\w+ \d+)\)(?: through \w+ \d+)?, the price of the index has (\w+)(?: by)? ((?:less than )?[\d.]+)%,?(?: \(through \w+\),?)? while the forward 12- ?month EPS estimate has (\w+)(?: by)? {N}%",['day','d1','px','d2','eps']),
 'ttm':(rf"trailing 12-month P/E ratio is {N},? ?(?:\([^)]*\),? ?)?which is (.*?\d\.\d.*?\d\.\d)\)?\. ",['ttm','ctx']),
 'target':(rf"bottom-up target price for the S&P 500 is {N}(?: \([^)]*\))?, which is {N}% (above|below) (?:the |\w+'s )(?:\(\w+\) )?closing price (?:\(on \w+\) )?of {N}",['target','up','dir','close'])}
MUST=['growth','start','guid','val','rev','fyg','ttm','target']
EN=dict(zero=0,one=1,two=2,three=3,four=4,five=5,six=6,seven=7,eight=8,nine=9,ten=10)
F=lambda x: None if x in(None,'') else float(str(x).replace(',','').replace('+',''))
def cnt(w): return EN[w.lower()] if w.lower() in EN else int(w)

def read(pdf,date,out,px=None,y10=None,mag=()):
    D_=datetime.date.fromisoformat
    if px and not 1<=(D_(date)-D_(px)).days<=5: sys.exit(f'STOP: --px {px} is not a day shortly before the issue of {date}')
    if y10 and not .5<=float(y10)<=20: sys.exit(f'STOP: --y10 is the yield in percent, for example 4.00, not {y10}')
    bad=[x for x in mag if not re.fullmatch(r'20\d\d(Q[1-4]|全年)=-?\d+(\.\d+)?,-?\d+(\.\d+)?',x)]
    if bad: sys.exit(f'STOP: --mag needs a form like 2031Q4=11.0,9.0 or 2032全年=12.0,10.0 (seven large companies first), not {" ".join(bad)}')
    shutil.rmtree(out+'/img',True); os.makedirs(out+'/img')                       # pictures of another PDF would be read as part of this one
    for x in('clean.txt','rows.json','rows_all.json','rows.xlsx','problems.txt','unknown.png','unknown.pkl'):
        if os.path.exists(out+'/'+x): os.remove(out+'/'+x)
    R=Reader(); rows=[]; have={}
    raw=subprocess.run(['pdftotext','-layout',pdf,'-'],capture_output=True,text=True,check=True).stdout; pages=raw.split('\f')
    clean=[]
    for i,p in enumerate(pages,1):
        ls=[re.sub(r'\s+',' ',l).strip() for l in p.splitlines()]
        ls=[l for l in ls if l and l!='EARNINGS INSIGHT' and not re.match(r'Copyright © \d{4} FactSet|FactSet Research Systems Inc\.|www\.factset\.com',l) and not re.fullmatch(r'\d+',l)]
        if ls: clean.append(f'[page {i}]\n'+'\n'.join(ls))
    open(out+'/clean.txt','w').write('\n'.join(clean))
    flat=[(i,re.sub(r'(\d+)- (year|month)',r'\1-\2',re.sub(r'\s+',' ',re.sub(r'^\[page \d+\]','',b)).replace('’',"'").replace('–','-'))) for i,b in ((int(re.match(r'\[page (\d+)\]',b).group(1)),b) for b in clean)]
    text=' '.join(t for _,t in flat)
    m=re.search(r'(January|February|March|April|May|June|July|August|September|October|November|December) (\d{1,2}), (\d{4})',text)
    mm=dict(zip('January February March April May June July August September October November December'.split(),range(1,13)))
    if not m or f'{m.group(3)}-{mm[m.group(1)]:02d}-{int(m.group(2)):02d}'!=date: R.prob.append(f'report date on page 1 is {m.group(0) if m else None}, not {date}')
    def add(ind,p,e,k,v,u,src,text_src=False):
        if v is None: return
        v=round(v/100,6) if u=='%' else v; key=(ind,p,e,k)
        if key in have:
            if abs(have[key]-v)>1e-6: R.prob.append(f'two values for {key}: {have[key]} (kept) and {v} ({src})')
            return
        have[key]=v; rows.append([date,ind,p,e,k,v,u,src])
    # charts
    subprocess.run(['pdfimages','-png','-p',pdf,out+'/img/c'],check=True)
    charts=[]
    for f in sorted(os.listdir(out+'/img')):
        im=Image.open(f'{out}/img/{f}')
        if im.size[0]<500: continue
        pg=int(f.split('-')[1]); ls=[x.strip() for x in pages[pg-1].splitlines() if x.strip()]; head=ls[1] if len(ls)>1 else ''
        charts.append((f,pg,head,np.asarray(im.convert('RGB')).astype(np.int16)))
    HEADS=(': Growth','Scorecard','Net Profit','Sector Level','Targets','Guidance','Surprise','Geographic','Bottom-Up'); seen=collections.Counter()
    eps=[]; Y0=int(date[:4])-1                                      # keep the year before the report, and its last quarter
    for f,pg,head,a in charts:
        if not any(x in head for x in HEADS): continue
        g=gray(a); ty=R.look('t',crop(g[4:62,4:-4]),f'{f} {head}')
        if ty is None: R.prob.append(f'chart title unknown: {f} page {pg} {head}'); continue
        ty,pr=ty; src=f'第{pg}页图表'; seen[ty]+=1
        if ty in('surprise_eps','surprise_rev'):
            md=dark(a); vals=[]
            for i in range(12):
                yc=int(round(97+43.93*i)); nm=R.look('n',crop(g[yc-12:yc+13,2:119]),f'{f} row {i}'); xs=np.where(md[yc-9:yc+10].mean(0)>0.9)[0]
                p=g[yc-7:yc+8,121:905].copy(); p[md[yc-7:yc+8,121:905]]=255; p[:,(p<250).mean(0)>0.95]=255
                t=R.digits(p,f'{f} row {i}'); v=num(t); vals.append((nm,v,(xs.min(),xs.max()) if len(xs) else None))
                if v is None or nm is None: R.prob.append(f'{f} {ty} row {i}: {nm} {t!r}'); continue
                add('盈利超预期幅度' if ty=='surprise_eps' else '营收超预期幅度',per(pr),CN[nm],'本期',v,'%',src)
            use=[(v,b) for n_,v,b in vals if b and v]; z=[b[0] for v,b in use if v>0]
            if z:
                z=np.median(z); L=[(v,(b[1]-z+1 if v>0 else b[0]-z)) for v,b in use]; k=np.median([l/v for v,l in L if abs(v)>1.5] or [l/v for v,l in L])
                R.prob+= [f'{f} {ty}: label {v} but bar says {l/k:.1f}' for v,l in L if abs(l-k*v)>max(3,.025*abs(l))]
            vv=[v for _,v,_ in vals if v]
            if vv!=sorted(vv,reverse=True): R.prob.append(f'{f} {ty}: values are not in falling order {vv}')
            continue
        if ty in('cy_eps','q_eps'): eps.append((f,pg,ty,a)); continue
        if ty not in('eps_growth','rev_growth','margin','fwd_pe','beat_eps','beat_rev','guid_pct'): continue
        t=table(a)
        if t is None: R.prob.append(f'{f} {ty} {pr}: no table found'); continue
        xs,ys=t; ent=[R.look('h',crop(g[ys[0]+1:ys[1],xs[i]+1:xs[i+1]]),f'{f} column {i}') for i in range(len(xs)-1)]
        if None in ent or len(set(ent))!=12: R.prob.append(f'{f} {ty} {pr}: columns {ent}'); continue
        if ty=='guid_pct' and head.startswith('Q'): pr=head[:7]
        pts=[]
        for r in range(1,len(ys)-1):
            y0,y1=ys[r]+1,ys[r+1]; lab=R.look('r',crop(g[y0:y1,24:xs[0]]),f'{f} row {r}')
            if lab is None: R.prob.append(f'{f} {ty} {pr}: row {r} label unknown'); continue
            for i,e in enumerate(ent):
                s=R.digits(g[y0:y1,xs[i]+1:xs[i+1]],f'{f} {lab} {e}'); v=num(s) if s else None
                if v is None:
                    if s: R.prob.append(f'{f} {ty} {pr} {lab} {e}: {s!r}')
                    elif (ty,lab,e)!=('fwd_pe','10-Yr Avg.','Real Estate'): R.prob.append(f'{f} {ty} {pr} {lab} {e}: empty cell')
                    continue
                pts.append((lab,e,v,i)); c=CN[e]
                if ty in('eps_growth','rev_growth'):
                    ind='盈利增速' if ty=='eps_growth' else '营收增速'
                    if lab=='Today': add(ind,per(pr),c,'本期',v,'%',src)
                    else: add(ind,per(pr),c,'对比日预期',v,'%',src+f'（{MON[lab]}的预期）')
                elif ty=='margin': add('净利率',per(pr),c,'本期' if lab=='Q'+pr[1]+pr[-2:] else '去年同期',v,'%',src)
                elif ty=='fwd_pe': add('远期市盈率','未来12个月',c,{'Fwd P/E':'本期','5-Yr Avg.':'5年均值','10-Yr Avg.':'10年均值'}[lab],v,'倍',src)
                elif ty in('beat_eps','beat_rev'): add('盈利超预期公司占比' if ty=='beat_eps' else '营收超预期公司占比',per(pr),c,{'Above':'高于预期','In-Line':'符合预期','Below':'低于预期'}[lab],v,'%',src)
                elif ty=='guid_pct': add('业绩指引占比','当前财年' if pr=='FY' else per(pr),c,{'Positive':'正面','Negative':'负面'}[lab],v,'%',src)
        if ty in('eps_growth','rev_growth','margin','fwd_pe'):          # bar heights must agree with the printed numbers
            top=ys[0]; obs=[]
            for lab,e,v,i in pts:
                kind='dark' if lab in('Today','Fwd P/E') or re.fullmatch(r'Q\d'+pr[-2:],lab) else 'blue' if lab=='5-Yr Avg.' else 'green' if lab=='10-Yr Avg.' else 'light'
                mk=COL[kind](a[66:top,xs[i]+1:xs[i+1]]); cols=np.where(mk.sum(0)>=1)[0]
                if len(cols)==0 or v==0: continue
                run=max(np.split(cols,np.where(np.diff(cols)>1)[0]+1),key=len); yy=np.where(mk[:,run].mean(1)>0.6)[0]
                if len(run)>=8 and len(yy): obs.append((lab,e,v,66+yy[0] if v>0 else 66+yy[-1]+1))
            if len(obs)>=5:
                v=np.array([o[2] for o in obs]); y=np.array([o[3] for o in obs],float); A=np.c_[np.ones(len(v)),-v]; w=np.ones(len(v),bool)
                for _ in range(4):
                    co,*_=np.linalg.lstsq(A[w],y[w],rcond=None); er=y-A@co; w=abs(er)<max(1.5,2.5*np.median(abs(er))+0.6)
                R.prob+= [f'{f} {ty} {pr} {o[0]} {o[1]}: printed {o[2]}, bar says {(co[0]-o[3])/co[1]:.1f}' for o,q in zip(obs,er) if abs(q)>1.6]
    # bottom-up EPS: labels above bars, grid lines run through them
    by=collections.defaultdict(list)
    for (sh,b),s_ in R.D['glyph'].items(): by[sh].append((np.frombuffer(b,np.uint8).reshape(sh).astype(int),s_))
    for sh,b,s_ in R.D['eps']: by[sh].append((np.frombuffer(b,np.uint8).reshape(sh).astype(int),s_))
    for f,pg,ty,a in eps:
        g=gray(a).copy(); W=g.shape[1]
        for y in range(64,g.shape[0]-60):
            r=g[y,60:W-14]; v,cn=np.unique(r,return_counts=True); mval=v[cn.argmax()]
            if mval<240 and cn.max()>0.35*len(r) and mval>80: g[y]=np.minimum(255,np.round(g[y]*255/mval))
        X=np.linspace(56,896,13); vals=[]; tops=[]
        for i in range(12):
            x0,x1=int(X[i])+1,int(X[i+1]); mid=(x0+x1)//2; col=(g[66:600,mid-8:mid+8]<200).mean(1); yy=np.where(col>0.3)[0]
            runs=[r for r in np.split(yy,np.where(np.diff(yy)>4)[0]+1) if len(r)>20]
            if not runs: vals.append(None); tops.append(None); continue
            tp=66+runs[-1][0]; s_=''
            for k in comps4(g[max(60,tp-19):tp-2,x0:x1]):
                b=k[4]
                if b.shape[0]<3 and b.shape[1]<3 and b.min()>200: continue
                best=min(((np.abs(t-b.astype(int)).max(),q) for t,q in by.get(b.shape,[])),default=(999,'?'),key=lambda z:z[0])
                if best[0]>30: R.unk.setdefault(('e',(b.shape,b.tobytes())),f'{f} bar {i}'); s_+='?'
                else: s_+=best[1]
            vals.append(num(s_)); tops.append(tp)
            if vals[-1] is None: R.prob.append(f'{f} {ty} bar {i}: {s_!r}')
        if None in vals: continue
        h=np.array([630-t for t in tops],float); vv=np.array(vals); A=np.c_[vv,np.ones(12)]; co,*_=np.linalg.lstsq(A,h,rcond=None); er=h-A@co
        R.prob+= [f'{f} {ty}: label {vals[i]} does not fit its bar' for i in range(12) if abs(er[i])>1.6]
        src=f'第{pg}页图表'
        if ty=='cy_eps':
            k=next((vals.index(KNOWN_EPS[y])-int(y) for y in sorted(KNOWN_EPS,reverse=True) if 'Q' not in y and KNOWN_EPS[y] in vals),None)
            if k is None: R.prob.append(f'{f} calendar years cannot be fixed, none of the values is in KNOWN_EPS: {vals}'); continue
            for i,x in enumerate(vals):
                if i-k>=Y0: add('自下而上每股盈利',f'{i-k}全年','标普500','本期',x,'美元',src)
        else:
            k=next(((vals.index(KNOWN_EPS[q]),int(q[:4])*4+int(q[-1])-1) for q in sorted(KNOWN_EPS,reverse=True) if 'Q' in q and KNOWN_EPS[q] in vals),None)
            if k is None: R.prob.append(f'{f} quarters cannot be fixed, none of the values is in KNOWN_EPS: {vals}'); continue
            for i,x in enumerate(vals):
                y,n=divmod(k[1]+i-k[0],4)
                if y>Y0 or (y==Y0 and n==3): add('自下而上每股盈利',f'{y}Q{n+1}','标普500','本期',x,'美元',src)
    for t,n in(('eps_growth',4),('rev_growth',4),('fwd_pe',1),('cy_eps',1),('q_eps',1),('margin',1),('surprise_eps',1),('surprise_rev',1),('beat_eps',1),('beat_rev',1),('guid_pct',2)):
        if seen[t]<n: R.prob.append(f'expected {n} chart(s) of type {t}, found {seen[t]}')
    # text
    T={}
    for k,(p,names) in P.items():
        m=re.search(p,text); T[k]=dict(zip(names,m.groups())) if m else None
    if T['guid'] is None:
        m=re.search(rf"guidance for (Q\d \d{{4}})\. Of these (\d+) companies, (\d+) ha\w+ issued negative EPS guidance and (\d+) ha\w+ issued positive EPS guidance",text)
        if m: T['guid']=dict(q=m.group(1),neg=m.group(3),pos=m.group(4))
    R.prob+= [f'text pattern not found: {k}' for k in MUST if T[k] is None]
    def pg(pat): return next((f'第{i}页正文' for i,t in flat if re.search(pat,t)),'正文')
    sp='标普500'; nw='未来12个月'; q=per(T['growth']['q']) if T['growth'] else None
    if T['val']:
        v=T['val']; s=pg(r'forward 12-month P/E ratio for the S&P 500 is')
        for k,c in(('pe','本期'),('pe5','5年均值'),('pe10','10年均值')): add('远期市盈率',nw,sp,c,F(v[k]),'倍',s)
    if T['ttm']:
        a_=re.findall(r'(5|10)-year average of ([\d.]+)',T['ttm']['ctx']); s=pg(r'trailing 12-month P/E ratio is'); add('过去12个月市盈率','过去12个月',sp,'本期',F(T['ttm']['ttm']),'倍',s)
        for y,x in a_: add('过去12个月市盈率','过去12个月',sp,y+'年均值',F(x),'倍',s)
        if len(a_)!=2: R.prob.append('trailing P/E averages: '+T['ttm']['ctx'][:120])
    if T['target']:
        if px: add('收盘价',px,sp,'本期',F(T['target']['close']),'点',pg(r'bottom-up target price for the S&P 500'))
        print('index close quoted by FactSet:',T['target']['close'],'| price date given:',px)
    for a_,b,c in re.findall(rf"For ((?:Q\d|CY) \d{{4}}), (?:analysts are (?:projecting|predicting|calling for)|S&P 500 companies are (?:expected to report|reporting)).{{0,60}}?earnings (?:growth )?of {N}%,? and (?:year-over-year growth in )?revenues? (?:growth )?of {N}%",text):
        s=pg(r'For '+a_+r', (analysts are|S&P 500 companies are)'); add('盈利增速',per(a_),sp,'本期',F(b),'%',s); add('营收增速',per(a_),sp,'本期',F(c),'%',s)
    if q: add('盈利增速',q,sp,'本期',F(T['growth']['eps_g']),'%','第1页正文')
    if T['start'] and T['growth'] and T['start']['q']==T['growth']['q']:
        m_,d_=T['start']['start_day'].split(); src_=next((r[7] for r in rows if r[1:5]==['盈利增速',q,sp,'对比日预期']),None)
        if src_ is None or f'（{mm[m_]}月{int(d_)}日的预期）' in src_: add('盈利增速',q,sp,'对比日预期',F(T['start']['eps_g_start']),'%','第1页正文')      # in the first issue of a quarter page 1 still speaks of the quarter end before: that is another number, not a mistake
    if T['rev']: add('营收增速',per(T['rev']['q']),sp,'本期',F(T['rev']['rev_g']),'%',pg(r'revenue growth rate for Q\d \d{4} is'))
    if T['margin'] and T['margin_ctx']:
        c=T['margin_ctx']['ctx']; s=pg(r'net profit margin for the S&P 500 for Q\d \d{4} is'); mp=per(T['margin']['q']); add('净利率',mp,sp,'本期',F(T['margin']['npm']),'%',s)
        for lab,pat in(('上季度',r"previous quarter's net profit margin of ([\d.]+)%"),('去年同期',r'year-ago net profit margin of ([\d.]+)%'),('5年均值',r'5-year average of ([\d.]+)%')):
            x=re.search(pat,c); add('净利率',mp,sp,lab,F(x.group(1)) if x else None,'%',s)
    for k,nm in(('surp_e','盈利超预期幅度'),('surp_r','营收超预期幅度')):
        if T[k]:
            s=pg(('earnings' if k=='surp_e' else 'revenues')+r' that are [\d.]+% above expectations'); add(nm,q,sp,'本期',F(list(T[k].values())[0]),'%',s)
            for y,x in re.findall(r'(1|5|10)-year average \(\+([\d.]+)%\)',T[k]['ctx']): add(nm,q,sp,y+'年均值',F(x),'%',s)
    if T['pos'] and T['negp']:
        s=pg(r'positive earnings surprises for Q\d')
        def sign(t,x,ph): return -F(x) if re.search(r'price decrease of '+re.escape(x),t) and not x.startswith(('-','+')) else F(x)
        for k,o,z in(('超预期公司','pos','pos_px'),('超预期公司5年均值','pos','pos_px5'),('不及预期公司','negp','neg_px'),('不及预期公司5年均值','negp','neg_px5')): add('财报前后股价平均涨跌',per(T[o]['q']),sp,k,sign(T[o]['_t'],T[o][z],z),'%',s)
    if T['guid']:
        s=pg('issued negative EPS guidance'); gq=per(T['guid']['q']); add('季度业绩指引公司数',gq,sp,'负面',cnt(T['guid']['neg']),'家',s); add('季度业绩指引公司数',gq,sp,'正面',cnt(T['guid']['pos']),'家',s)
    if T['fyg']:
        s=pg(r'issued EPS guidance for the current (?:\(unreported\) )?fiscal year'); add('全年业绩指引公司数','当前财年',sp,'负面',int(T['fyg']['neg']),'家',s); add('全年业绩指引公司数','当前财年',sp,'正面',int(T['fyg']['pos']),'家',s)
    if T['score']: add('已公布业绩公司占比',per(T['score']['q']),sp,'本期',F(T['score']['reported'].replace('%','')),'%','第1页正文')
    if T['score_n']: add('已公布业绩公司数',per(T['score_n']['q']),sp,'本期',int(T['score_n']['n']),'家','第1页正文')
    z=T['since']
    if z and 'less' not in z['px']:
        s=pg('the price of the index has'); sg=lambda w,x:F(x)*(1 if w=='increased' else -1); p='自'+MONL[z['day']]
        add('上季末以来变化',p,sp,'指数价格',sg(z['d1'],z['px']),'%',s); add('上季末以来变化',p,sp,'远期每股盈利',sg(z['d2'],z['eps']),'%',s)
    if px and y10: add('10年期美债收益率',px,'市场','本期',float(y10),'%','美国财政部数据（经FMP），不是FactSet数据')
    x=[(m.group(1),m.group(2)) for m in re.finditer(TWO,text) if all(n in text[max(0,m.start()-500):m.start()] for n in('NVIDIA','Micron'))]      # full years only: the reference column next to the three gates in 总览
    for a_,b in x[:1]: add('盈利增速（去掉英伟达和美光）',per(a_),sp,'本期',F(b),'%',pg(r'these two companies were excluded, the \w+[^%]{0,60}S&P 500 for CY'))
    if not x and any(all(n in text[max(0,m.start()-500):m.end()] for n in('NVIDIA','Micron')) for m in re.finditer(r'(?:exclud|without)[^%]{0,120}S&P 500[^%]{0,40}CY \d{4}',text)): R.prob.append('the text seems to give the full-year growth of the S&P 500 without NVIDIA and Micron in other words: read it, adapt the pattern (盈利增速（去掉英伟达和美光）)')
    for m_ in mag:                                     # e.g. 2031Q4=11.0,9.0 : seven large companies, other 493
        p,v=m_.split('='); a_,b=v.split(','); add('盈利增速（七巨头对比）',p,'七巨头','本期',float(a_),'%','专题文章'); add('盈利增速（七巨头对比）',p,'其余493家','本期',float(b),'%','专题文章')
        x,y=[[m.start() for m in re.finditer(r'(?<![\d.])'+re.escape(f'{abs(float(v)):.1f}%'),text)] for v in(a_,b)]
        if not any(abs(i-j)<500 for i in x for j in y): R.prob.append(f'--mag {m_}: these two numbers do not stand together in the text of this issue. Read them from this PDF again; a corrected version may have changed them')
    json.dump(rows,open(out+'/rows.json','w'),ensure_ascii=False,indent=0); open(out+'/problems.txt','w').write('\n'.join(R.prob))
    if R.unk:
        it=list(R.unk.items()); idx=[]; n=collections.Counter()
        im=Image.new('L',(4*420,(len(it)+3)//4*110),255); d=ImageDraw.Draw(im)
        for i,((k,key),wh) in enumerate(it):
            tag=f'{k}{n[k]}'; n[k]+=1; idx.append((tag,k,key)); t=Image.fromarray(np.frombuffer(key[1],np.uint8).reshape(key[0])); z=min(5,max(1,int(min(400/t.width,80/t.height))))
            x,y=(i%4)*420,(i//4)*110; d.text((x+2,y+2),f'{tag}  {wh}',fill=0); im.paste(t.resize((t.width*z,t.height*z),0),(x+4,y+18))
        im.save(out+'/unknown.png'); pickle.dump(idx,open(out+'/unknown.pkl','wb'))
    elif os.path.exists(out+'/unknown.pkl'): os.remove(out+'/unknown.pkl')
    print(len(rows),'rows |',len(R.prob),'problems |',len(R.unk),'unknown pictures'+(' -> look at '+out+'/unknown.png' if R.unk else ''))
    for p in R.prob[:60]: print('  -',p)
    return rows
def learn(out,js):
    D=dictionary(); idx={t:(k,key) for t,k,key in pickle.load(open(out+'/unknown.pkl','rb'))}
    for t,v in json.loads(js).items():
        k,key=idx[t]
        if k=='e': D['eps'].append((key[0],key[1],v))
        else: D[{'g':'glyph','h':'header','r':'row','t':'title','n':'name'}[k]][key]=tuple(v) if k=='t' else v
    pickle.dump(D,open(DICT,'wb')); print('learned',len(json.loads(js)))
if __name__=='__main__':
    a=sys.argv[1:]
    if a and a[0]=='--learn': learn(a[1],a[2])
    else:
        opt=lambda n:a[a.index(n)+1] if n in a else None; mag=[]; on=False
        for x in a: on=x=='--mag' or on and not x.startswith('--'); mag+=[x] if on and x!='--mag' else []
        read(a[0],a[1],a[2],opt('--px'),opt('--y10'),mag)
