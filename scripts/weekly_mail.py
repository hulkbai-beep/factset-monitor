"""The weekly e-mail to the user: one issue compared with the issue before it. Writes files only, sends nothing.

  python3 weekly_mail.py <raw_rows.json> <date of the issue> <mail.json> <out folder> --sheet <export of the Sheet after the update> [--before <export made before the update>]

mail.json is written by hand for every issue, in Chinese, full sentences, only facts of this issue:
  {"quarter":"2030Q4",      the quarter that the issue is about, the same as in week.json
   "lead":["..."],          one or two sentences: what matters most this week
   "news":["..."],          what changed and, only where FactSet says so, why
   "topics":["..."],        the articles of the week (no target prices, no ratings)
   "next":["..."]}          reading notes, when the next issue comes
Out: mail.html, mail.txt, subject.txt. The tables, the names and the changes come from raw_rows.json, the three screens from 总览!A5, the three reference columns from 总览!L46:N57.
CHECK lines: a number in mail.json that stands neither in clean/<date>.txt nor in the rows of the two issues. Look it up, correct it, or be sure that it was worked out correctly."""
import sys,json,os,re,html
from openpyxl import load_workbook
from paths import WORK,config,files
A=sys.argv[1:]; opt=lambda n:A[A.index(n)+1] if n in A else None
if len(A)<4: sys.exit(__doc__)
raw,day,notes,out=A[:4]; R=json.load(open(raw)); M=json.load(open(notes))
if set(M)!={'quarter','lead','news','topics','next'}: sys.exit('STOP: mail.json needs exactly quarter, lead, news, topics, next')
days=sorted({r[0] for r in R})
if day not in days or days.index(day)==0: sys.exit('STOP: no such issue, or none before it: '+day)
prev=days[days.index(day)-1]; D={d:{tuple(r[1:5]):r[5] for r in R if r[0]==d} for d in(prev,day)}
SP='标普500'; SEC=['信息技术','通信服务','可选消费','必需消费','医疗保健','金融','工业','能源','原材料','房地产','公用事业']
q=M['quarter']; y=int(q[:4]); cn=lambda d:f'{int(d[:4])}年{int(d[5:7])}月{int(d[8:])}日'; name=lambda p:p[:4]+'年'+('全年' if p.endswith('全年') else '一二三四'[int(p[-1])-1]+'季度')
g=lambda d,p,s,item='盈利增速':D[d].get((item,p,s,'本期'))
pct=lambda x:'没有给出' if x is None else f'{x*100:.1f}%'
def diff(a,b,k=100,unit='个百分点'):
    if a is None or b is None: return '无法比较'
    x=round((b-a)*k,2 if unit=='美元' else 1); return '不变' if x==0 else f'{x:+.{2 if unit=="美元" else 1}f}{unit}'
def beat(d,p):
    if g(d,p,SP) is None or any(g(d,p,s) is None for s in SEC): return None
    return sorted((s for s in SEC if g(d,p,s)>g(d,p,SP)),key=lambda s:-g(d,p,s))
def roster(p):
    a,b=beat(prev,p),beat(day,p)
    if b is None: return f'{name(p)}：这一期没有给出全部板块的数字。'
    t=f'{name(p)}：标普500增长{pct(g(day,p,SP))}，高于它的有{len(b)}个板块：'+'、'.join(f'{s}（{pct(g(day,p,s))}）' for s in b)+'。' if b else f'{name(p)}：没有板块高于标普500的{pct(g(day,p,SP))}。'
    if a is None: return t+'上一期没有给出，不能比较。'
    new,gone=[s for s in b if s not in a],[s for s in a if s not in b]
    return t+('名单和上一期相同。' if not new and not gone else ('新进入：'+'、'.join(new)+'。' if new else '')+('掉出：'+'、'.join(gone)+'。' if gone else ''))
def table(p):                                            # sectors from high to low; those above the S&P 500 stand above its row
    if g(day,p,SP) is None or any(g(day,p,s) is None for s in SEC): return None
    return [(s,pct(g(prev,p,s)),pct(g(day,p,s)),diff(g(prev,p,s),g(day,p,s)),s==SP,g(day,p,s)>g(day,p,SP)) for s in sorted([SP]+SEC,key=lambda s:(-g(day,p,s),s!=SP))]
def one(item,per=None,kind='本期'):                     # a number of the index in both issues
    return [next((v for k,v in D[d].items() if k[0]==item and k[2]==SP and k[3]==kind and per in(None,k[1])),None) for d in(prev,day)]
big=[]
recent=days[max(0,days.index(day)-6):days.index(day)+1]; Y=sorted({r[2] for r in R if r[0] in recent and r[1]=='盈利增速' and r[3]==SP and r[4]=='本期' and r[2].endswith('全年')}); ny=Y[-1]      # the full years that FactSet follows now; the last one is 'next year'
nextq=f'{y+(q[-1]=="4")}Q{int(q[-1])%4+1}'
for p in[q,nextq]+[x for x in Y if int(x[:4])>=int(ny[:4])-1]:
    a,b=g(prev,p,SP),g(day,p,SP)
    if b is not None: big.append((name(p)+'盈利增速',pct(a),pct(b),diff(a,b)))
for t,i,p,k,u,f in((f'{ny[:4]}年每股盈利预期','自下而上每股盈利',ny,1,'美元','{:.2f}美元'),('远期市盈率','远期市盈率',None,1,'倍','{:.1f}倍'),('标普500收盘价','收盘价',None,None,'','{:,.2f}')):
    a,b=one(i,p)
    if b is None: continue
    big.append((t,'没有给出' if a is None else f.format(a),f.format(b),'无法比较' if a is None else f'{(b/a-1)*100:+.1f}%' if k is None else diff(a,b,k,u)))
def screens(x):
    t=str(load_workbook(x,read_only=True,data_only=True)['总览']['A5'].value); m=re.search('三关都明确通过：(.*?)。',t); return m.group(1) if m else sys.exit('STOP: 总览!A5 does not name the three screens')
s=screens(opt('--sheet')) if opt('--sheet') else sys.exit('STOP: --sheet is missing'); b=screens(opt('--before')) if opt('--before') else None
three=f'三关都明确通过的板块：{s}。'+('' if b is None else '和上一期相同。' if b==s else f'上一期是：{b}。')
def reference(x):                                        # columns L to N beside the three screens: (growth without the two companies, [names above it], [revision above the index], [P/E gap below the index]); None for an export that has no such columns
    ws=load_workbook(x,read_only=True,data_only=True)['总览']; r=[[c for c in w] for w in ws.iter_rows(min_row=45,max_row=57,max_col=15,values_only=True)]
    if '英伟达' not in str(r[0][11]): return None
    if [w[0] for w in r[1:]]!=[SP]+SEC: sys.exit('STOP: 总览 rows 46 to 57 are not the 12 names')
    num=lambda v:v if isinstance(v,(int,float)) else None; z=[(w[0],w[11],num(w[12]),num(w[13])) for w in r[2:]]
    return num(r[1][11]),sorted((s for s,k,_,_ in z if k=='通过'),key=lambda s:-(g(day,ny,s) or 0)),[s for s,_,m,_ in sorted(z,key=lambda w:-(w[2] or 0)) if m and m>0],[s for s,_,_,p in sorted(z,key=lambda w:w[3] or 0) if p and p<0]
ref,ref0=reference(opt('--sheet')),reference(opt('--before')) if opt('--before') else None
if ref is None: sys.exit('STOP: 总览 has no reference columns L to N beside the three screens')
EX='盈利增速（去掉英伟达和美光）'; exd=max((r[0] for r in R if r[1]==EX and r[2]==ny and r[0]<=day),default=None)
def told(i,t):
    a=ref0 and ref0[i]; n='、'.join(ref[i]) or '没有板块'; same='' if ref0 is None else '上一期还没有这个数。' if i==1 and ref0[0] is None else '和上一期相同。' if set(a)==set(ref[i]) else f'上一期是：{"、".join(a) or "没有板块"}。'
    return f'{t}：{n}。{same}'
refs=[told(1,f'去掉英伟达和美光，标普500的{name(ny)}增速是{pct(ref[0])}（{int(exd[5:7])}月{int(exd[8:])}日那期{"" if exd==day else "，这一期没有给"}），高于它的板块') if exd else f'FactSet还没有给过标普500去掉英伟达和美光以后的{name(ny)}增速。',told(2,f'过去13周，{name(ny)}盈利预测的修正幅度高于标普500的板块'),told(3,'远期市盈率和自己的5年均值比，偏离低于标普500的板块')]
text=open(f'{WORK}/clean/{day}.txt').read().replace(',','')
known=set(re.findall(r'\d+(?:\.\d+)?',text)); 
for d in D:
    for v in D[d].values(): known|={f'{abs(v)*100:.1f}',f'{abs(v):.1f}',f'{abs(v):.2f}'}
for k in('lead','news','topics','next'):
    for t in M[k]:
        for n in re.findall(r'\d+(?:\.\d+)?',re.sub(r'标普500|\d+年|\d+月|\d+日','',t).replace(',','')):
            if n not in known: print('CHECK:',n,'in',k+':',t[:120])
cfg=config('sheet_id'); L=[('追踪表',f'https://docs.google.com/spreadsheets/d/{cfg["sheet_id"]}/edit')]
if cfg.get('doc_id'): L.append(('追踪报告',f'https://docs.google.com/document/d/{cfg["doc_id"]}/edit'))
if day in files(): L.append(('这一期的原始PDF',f'https://drive.google.com/file/d/{files()[day]}/view'))
else: print('CHECK: no PDF link for',day,'in files.json')
HOW='“变化”是两期报告上印的数字相减，不等于分析师上调或下调了多少，因为FactSet有时会重算以前的数字。'
e=html.escape; H=[]; T=[]; F="font-family:-apple-system,'PingFang SC','Microsoft YaHei',Arial,sans-serif"
def para(t): H.append(f'<p style="margin:0 0 10px">{e(t)}</p>'); T.append(t)
def head(t): H.append(f'<h3 style="font-size:16px;margin:24px 0 8px">{e(t)}</h3>'); T.extend(['','【'+t+'】'])
def items(x): H.append('<ul style="margin:0;padding-left:20px">'+''.join(f'<li style="margin:0 0 8px">{e(t)}</li>' for t in x)+'</ul>'); T.extend('· '+t for t in x)
def grid(first,rows):
    h=''.join(f'<th align="{"right" if i else "left"}">{e(x)}</th>' for i,x in enumerate((first,f'上期 {int(prev[5:7])}/{int(prev[8:])}',f'本期 {int(day[5:7])}/{int(day[8:])}','变化')))
    b=''
    for w in rows:
        bg=' bgcolor="#dddddd"' if len(w)>4 and w[4] else ' bgcolor="#e6f4ea"' if len(w)>4 and w[5] else ''
        b+=f'<tr{bg}>'+''.join(f'<td{" align=right" if i else ""}>{e(x)}</td>' for i,x in enumerate(w[:4]))+'</tr>'; T.append(f'{w[0]}：上期{w[1]}，本期{w[2]}，{w[3]}')
    H.append(f'<table width="100%" cellpadding="5" cellspacing="0" style="font-size:14px"><tr>{h}</tr>{b}</table>')
para(f'这一期是{cn(day)}，上一期是{cn(prev)}。')
[para(t) for t in M['lead']]
head('谁跑赢标普500'); items([roster(q),roster(ny),three]); para('“跑赢”指盈利同比增速高于标普500，不是股价涨得更多。'); para('下面三条只作参考，不计入三关（板块增速没有去掉英伟达和美光）：'); items(refs)
head('这一周的变化'); items(M['news'])
head('标普500主要数字'); grid('指标',big)
for p in(q,ny):
    head(f'{name(p)}盈利增速，按板块'); t=table(p); grid('板块',t) if t else para('这一期没有给出全部板块的数字。')
para('绿色的板块高于标普500，灰色那一行是标普500。'+HOW)
if M['topics']: head('FactSet本周专题'); items(M['topics'])
if M['next']: head('读数时注意'); items(M['next'])
H.append('<p style="margin:24px 0 0">'+' · '.join(f'<a href="{u}">{e(n)}</a>' for n,u in L)+'</p>'); T.append(''); T.extend(f'{n}：{u}' for n,u in L)
para('这封邮件由Claude在每周更新后自动写成，只供你个人参考，不是买卖建议。')
os.makedirs(out,exist_ok=True); w=lambda n,t:open(f'{out}/{n}','w',encoding='utf-8').write(t)
w('mail.html',f'<div style="{F};font-size:15px;line-height:1.6;color:#222;max-width:640px">'+''.join(H)+'</div>'); w('mail.txt','\n'.join(T)+'\n'); w('subject.txt',f'FactSet每周汇总：{cn(day)}这一期')
print(open(out+'/subject.txt').read()); print('\n'.join(T))
