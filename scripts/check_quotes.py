"""Does every number that was typed into topics.json and report.json stand in the issue it is taken from (clean/<date>.txt)?

  python3 check_quotes.py [2031-01-10]      with a date it also prints, for every number of that issue, the sentences in which it stands

A number of another issue: write the paragraph with "issue": that date in report.json; in topics.json put the date behind the text, ["title","text",{"12.3%":"2031-01-03"}].
A number that you worked out yourself, or that comes from the Sheet: {"12.3%":"own"}, the same way in report.json as "other":{...}; own numbers are listed, check them by hand.
'missing 0' only says that each number stands somewhere in the issue. Whether sector, quarter and direction are right, you see by reading the printed sentences."""
import re,sys,os
from paths import WORK,load
WORD=dict(zip(map(str,range(1,12)),'one two three four five six seven eight nine ten eleven'.split()))
def nums(s):
    s=re.sub(r'\]\(https?://[^)]+\)|\d{4}年|\d+月\d+日|\d+月|[一二三四]季度|标普500|493家','',s)
    for m in re.finditer(r'(-?\d[\d,]*\.?\d*)(亿美元|%|倍|美元|家|个|年|天)?',s): yield m[1].replace(',',''),m[2] or ''
def ok(t,n,u):
    a=n.lstrip('-')
    if u=='亿美元': v=float(a)/10; return any(x in t for x in(f'{v:g} billion',f'{v:.1f} billion',f'{v:.2f} billion'))
    return bool(re.search(rf'(?<![\d.]){re.escape(a)}(?![\d]|\.\d)',t) or a in WORD and re.search(rf'\b{WORD[a]}\b',t,re.I))
def text(d):
    f=f'{WORK}/clean/{d}.txt'; return re.sub(r'\s+',' ',open(f,encoding='utf-8').read()).replace('\u2013','-').replace(',','') if os.path.exists(f) else None
def items():
    for d,v in load('topics.json',{}).items():
        for x in v: yield d,x[0],x[0]+'。'+x[1],x[2] if len(x)>2 else {}
    r=load('report.json',{})
    for p in r.get('conclusion',[])+[p for c in r.get('chapters',[]) for p in c['paras']]: yield p.get('issue'),'report: '+p['text'][:16],p['text'],p.get('other',{})
def main(day=None):
    n=bad=own=0
    for d,name,s,other in items():
        for a,u in nums(s):
            n+=1; e=other.get(a+u,d)
            if e=='own': own+=1; print('own number, check it by hand:',a+u,'|',name); continue
            t=text(e) if e else None
            if t is None or not ok(t,a,u): bad+=1; print('MISSING' if t is not None else f'no text of the issue {e} for',a+u,'|',e,'|',name); continue
            if d==day: print(f'{name} | {a}{u} ({e})'); [print('    ·',x[:420]) for x in sorted((x for x in re.split(r'(?<=[.!?])\s+(?=[A-Z“"•])',t) if ok(x,a,u)),key=len)[:3]]
    print('numbers',n,'missing',bad,'own',own); return bad
if __name__=='__main__': sys.exit(bool(main(*sys.argv[1:2])))
