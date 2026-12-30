"""Values for the report, read from the Google Sheet's own export so that both files show the same numbers.

The numbers by issue come from the tab 原始数据. The four quarters, the two years, the start of the window and the first day of the share price comparison are the parameters of the Sheet
(参数和说明 B6:B11, B14, B18). Only the three gates (总览), 七巨头 (财报季) and the path of the quarters (图表数据) are read from the other tabs.
Some issues leave out a chart (next year's growth, P/E, EPS): D['rev'], D['y2hist'], D['pes'] and D['eps'] then have no entry for that issue, and the gates of the Sheet
use the last issue that has it."""
import openpyxl,re
SECT=['信息技术','通信服务','可选消费','必需消费','医疗保健','金融','工业','能源','原材料','房地产','公用事业']
ALL=['标普500']+SECT; SP5='标普500'
def load(path):
    wb=openpyxl.load_workbook(path,data_only=True); D={}; T={}; pa=wb['参数和说明']
    QUART={f'Q{r-5}':pa.cell(r,2).value for r in range(6,10)}; YEARS=[pa['B10'].value,pa['B11'].value]; FIRST=str(pa['B18'].value)[:10]; D['years']=YEARS
    for r in wb['原始数据'].iter_rows(min_row=2,values_only=True):       # metric -> (issue, period, sector, kind) -> value
        if r[0]: T.setdefault(r[1],{})[str(r[0])[:10],r[2],r[3],r[4]]=(r[5],r[7])
    V={k[:3]:v[0] for k,v in T['盈利增速'].items() if k[3]=='本期'}; B={k[:3]:v[0] for k,v in T['盈利增速'].items() if k[3]=='对比日预期'}
    D['growth'],D['base'],D['win']=V,B,{}
    for per in sorted({k[1] for k in V}):
        for d in sorted({k[0] for k in V if k[1]==per}):
            if all((d,per,x) in V for x in ALL): D['win'].setdefault(per,{})[d]=sorted([x for x in SECT if V[d,per,x]>V[d,per,SP5]],key=lambda x:-V[d,per,x])
    def last(per):                                                       # the last issue that lists the period for the index and every sector
        if per not in D['win']: raise SystemExit(f'STOP: no issue gives the growth of {per} for all 11 sectors. 参数和说明 B6:B11 may only name periods that FactSet already gives by sector')
        return max(D['win'][per])
    D['last']={p:last(p) for p in D['win']}
    # ---- growth of the four quarters and the two years, share prices
    NAMES={**{k:p for k,p in QUART.items() if p in D['win']},'Y1':YEARS[0],'Y2':YEARS[1]}; at=lambda p:{s:V[last(p),p,s] for s in ALL}; D['g']={k:at(p) for k,p in NAMES.items()}
    Y2_=YEARS[1]
    D['limits']=(pa['B12'].value,pa['B13'].value)                                              # of gates 2 and 3, for example (.002, .1)
    D['four']=[pa.cell(r,2).value for r in range(6,10)]; D['four_v']=[at(p) for p in D['four']]; D['four_state']=[str(wb['总览'].cell(10,c).value) for c in range(2,6)]      # 已公布, 已公布45% or 预期
    D['year_state']=[str(wb['总览'][c].value) for c in('G10','H10')]                            # 预期 or 已公布, typed in the Sheet
    D['four_n']={s:sum(v[s]>v[SP5] for v in D['four_v']) for s in SECT}                       # in how many of these four quarters the sector grew faster than the index
    D['etf']={}; D['px_days']=sorted({(k[0],k[1][:10]) for k in T['股价（行业ETF）']})     # issue and day of its closing prices
    for (d,per,s,kind),v in T['股价（行业ETF）'].items(): D['etf'].setdefault(s,{})[per[:10]]=v[0]
    def price(a,b):                                                      # from the close of day a to the close of day b. The index: its own change; the sectors: their ETF, points above the index
        for x in(a,b):
            if any(x not in D['etf'].get(s,{}) for s in ALL): raise SystemExit(f"STOP: 原始数据 has no closing prices of {x} (股价（行业ETF）). It has those of {', '.join(sorted(D['etf'][SP5]))}")
        px={s:D['etf'][s][b]/D['etf'][s][a]-1 for s in ALL}; return {s:px[s] if s==SP5 else (px[s]-px[SP5])*100 for s in ALL}
    PX=(str(pa['B14'].value)[:10],max(p for _,p in D['px_days'])); D['price']=price; D['px']=PX; D['g']['price']=price(*PX)
    # ---- quarter ends: estimate on the last day of the quarter, result, by how much earnings beat the estimates
    sur={k[:3]:v[0] for k,v in T['盈利超预期幅度'].items() if k[3]=='本期'}; D['season']={}
    for q in (p for p in D['win'] if re.fullmatch(r'\d{4}Q\d',p)):
        d=last(q); D['season'][q]={s:dict(act=V[d,q,s],est=B.get((d,q,s)),sur=sur.get((d,q,s))) for s in ALL}
        for v in D['season'][q].values(): v['diff']=None if v['est'] is None else (v['act']-v['est'])*100      # points above the estimate
    D['qe']=D['season']
    # ---- revisions of the profit of Y2 since the issue `start`: (1+last year)(1+Y1)(1+Y2), neighbouring issues, restatement of the same comparison date taken out
    def revisions(Y1,Y2,start):
        Y0=str(int(Y1[:4])-1)+'全年'; comp={k[0]:re.search('（(.+?)的预期',v[1]).group(1) for k,v in T['盈利增速'].items() if k[1:]==(Y2,SP5,'对比日预期')}; out={}
        old=lambda X,d,s:(lambda c:(X.get((c[-1],Y0,s)) or 0) if c else 0)([x for x in sorted({k[0] for k in V if k[1:]==(Y0,SP5)}) if x<=d])
        tot=lambda X,d,s:None if X.get((d,Y1,s)) is None or X.get((d,Y2,s)) is None else (1+X[d,Y1,s])*(1+X[d,Y2,s])*(1+old(X,d,s))
        for s in ALL:
            p=None
            for d in sorted({k[0] for k in V if k[0]>=start}):
                t,c=tot(V,d,s),tot(B,d,s)
                if t is None: continue
                x=1.0 if p is None else p[3]*t/p[1]/(c/p[2] if comp[d]==comp[p[0]] and c and p[2] else 1); out.setdefault(d,{})[s]=x-1; p=(d,t,c,x)
        return out
    D['comp']={k[0]:re.search('（(.+?)的预期',v[1]).group(1) for k,v in T['盈利增速'].items() if k[1:]==(YEARS[1],SP5,'对比日预期')}      # issue -> the quarter end that it compares with
    Y1,Y2=YEARS; days=sorted({k[0] for k in V if k[0]>=FIRST}); D['rev']=revisions(Y1,Y2,FIRST); D['revisions']=revisions
    D['y2hist']={d:{s:V[d,Y2,s] for s in ALL} for d in days if all((d,Y2,s) in V for s in ALL)}; D['y2hist_period']=Y2
    # ---- the index in every issue
    D['eps']={k[:2]:v[0] for k,v in T['自下而上每股盈利'].items() if k[3]=='本期'}; D['close_day']={k[0]:k[1] for k in T['收盘价']}      # (issue, period) -> EPS of the index; issue -> day of its closing price
    one=lambda m,d,kind,per=None,s=SP5:next((v[0] for k,v in T[m].items() if k[0]==d and k[2]==s and k[3]==kind and per in(None,k[1])),None); D['idx']={}
    for d in sorted({k[0] for k in T['收盘价']}):
        c,pe,y=one('收盘价',d,'本期'),one('远期市盈率',d,'本期'),one('10年期美债收益率',d,'本期',s='市场'); neg,pos=one('全年业绩指引公司数',d,'负面'),one('全年业绩指引公司数',d,'正面')
        D['idx'][d]={'收盘价（点）':c,'远期市盈率':pe,'5年均值':one('远期市盈率',d,'5年均值'),'10年均值':one('远期市盈率',d,'10年均值'),'10年期美债':y,'盈利收益率减美债（百分点）':(1/pe-y)*100 if pe and y is not None else None,
            '当年每股盈利（美元）':one('自下而上每股盈利',d,'本期',Y1),'次年每股盈利（美元）':one('自下而上每股盈利',d,'本期',Y2),'全年指引为负面的公司占比':neg/(neg+pos) if neg is not None and pos is not None else None}
    P={k[:3]:v[0] for k,v in T['远期市盈率'].items() if k[3]=='本期'}; D['pes']={}
    for (d,per,s),v in P.items(): D['pes'].setdefault(d,{})[s]=v
    D['pes']={d:v for d,v in D['pes'].items() if SP5 in v}
    # ---- from the other tabs
    ws=wb['总览']; g0=next(r for r in range(24,60) if ws.cell(r,1).value=='板块' and '第一关' in str(ws.cell(r,3).value))
    head=[str(ws.cell(g0,c).value).replace('\n','') for c in range(2,12)]; assert head==[Y2+'增速','第一关增速','4周修正','13周修正','第二关修正','远期市盈率','比5年均值高低','比10年均值高低','第三关估值','明确通过几关'],head
    rows={ws.cell(r,1).value:r for r in range(g0+1,g0+13)}; names=['y2','k1','r4','r13','k2','pe','gap','gap10','k3','n']
    D['gate']={s:{n:ws.cell(rows[s],i+2).value for i,n in enumerate(names)} for s in ALL}; new=max(d for d,v in D['pes'].items() if len(v)==len(ALL))      # some issues give the P/E of the index only
    for s in ALL: D['gate'][s].update(pe5=one('远期市盈率',new,'5年均值',s=s),pe10=one('远期市盈率',new,'10年均值',s=s))
    assert all(x in str(ws.cell(g0,c).value) for c,x in((12,'英伟达'),(13,'修正'),(14,'估值'))),'总览: the three reference columns L to N are not beside the three gates'
    for s in ALL: D['gate'][s].update(zip(('x1','x13','xpe'),[ws.cell(rows[s],c).value for c in(12,13,14)]))      # gate 1 without NVIDIA and Micron; 13-week revision and P/E gap, points above the index
    D['ex']=max(((k[0],v[0]) for k,v in T.get('盈利增速（去掉英伟达和美光）',{}).items() if k[1]==Y2),default=(None,None)); assert D['ex'][1]==(D['gate'][SP5]['x1'] or None),'总览 L46 differs from 原始数据: run check_sheet.py'
    top={ws.cell(r,1).value:r for r in range(11,23)}
    for i,p in enumerate(D['four']): assert all(abs(ws.cell(top[s],2+i).value-D['four_v'][i][s])<1e-9 for s in ALL),f'{p} in 总览 differs from 原始数据: run check_sheet.py'
    ws=wb['板块修正']; D['ago4'],D['ago13']=[str(ws[c].value)[:10] for c in('H4','K4')]      # the issues that the 4-week and the 13-week revisions are counted from
    tab={str(ws.cell(r,1).value)[:10]:{s:ws.cell(r,i+2).value for i,s in enumerate(ALL)} for r in range(8,61) if ws.cell(r,1).value and isinstance(ws.cell(r,2).value,(int,float))}; a=min(tab)
    assert all(abs((1+D['rev'][d][s])/(1+D['rev'][a][s])-1-tab[d][s])<1e-7 for d in tab for s in ALL),'the revisions in 板块修正 differ from 原始数据: run check_sheet.py'
    ws=wb['财报季']; r=next((r for r in range(30,70) if ws.cell(r,1).value=='期间' and ws.cell(r,2).value=='七巨头'),None); D['mag'],D['mag_day']={},{}       # period -> (七巨头, 其余493家), and the issue that gave the two numbers (column F)
    if r is None: raise SystemExit('STOP: the table 七巨头 on the tab 财报季 is not between rows 30 and 70')
    while ws.cell(r+1,1).value:                                          # down to the first empty row
        r+=1; k,b,c=(ws.cell(r,x).value for x in(1,2,3))
        if isinstance(b,(int,float)) and isinstance(c,(int,float)): D['mag'][k]=(b,c); D['mag_day'][k]=str(ws.cell(r,6).value)[:10]
    ws=wb['图表数据']; D['path']=[(ws.cell(r,19).value,ws.cell(r,20).value,ws.cell(r,21).value is not None) for r in range(5,13)]      # index growth of eight quarters
    return D
if __name__=='__main__':
    import sys,json
    D=load(sys.argv[1]); print(json.dumps({k:(v if k in('g','gate','path','mag') else list(v)[:3]) for k,v in D.items()},ensure_ascii=False,default=str)[:6000])
