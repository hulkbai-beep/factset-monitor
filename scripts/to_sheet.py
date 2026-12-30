"""Add one issue to the tracking Sheet. <work dir> lies in the work folder made by start.sh, next to raw_rows.json (../iss): 1) and 2) compare the issue with the rows stored there.

1) python3 to_sheet.py <work dir> <prices.json>
   <work dir>/rows.json (from issue.py) + prices -> <work dir>/rows.xlsx, which is uploaded as a temporary Google Sheet.
   prices.json holds the closing prices of the trading day before the report (from FMP), the index and the 11 sector ETFs:
   {"date":"2031-01-09","标普500":..,"信息技术":..,"通信服务":..,"可选消费":..,"必需消费":..,"医疗保健":..,"金融":..,"工业":..,"能源":..,"原材料":..,"房地产":..,"公用事业":..}
   (XLK XLC XLY XLP XLV XLF XLI XLE XLB XLRE XLU). The 10-year Treasury yield goes into issue.py with --y10.
   In the first issue after a quarter ends, add "季末":{"date":"2030-12-31","标普500":..,...} with the closing prices of the last trading day of the quarter:
   it can then be chosen as 股价比较的起点 in 参数和说明 (B14).
   Prints a CHECK line for everything that looks unusual next to the last stored issue: charts that are gone, large jumps, unknown periods, missing closing prices. Each of them may be right:
   look at the PDF, and correct rows.json or prices.json when it is not.
2) python3 to_sheet.py --requests <work dir> <row count of 原始数据 now> <sheetId of the tab copied into the tracker> <week.json>
   prints the update_spreadsheet requests: append the rows, move the filter, delete the copied tab, insert row 5 in 每周要点.
   week.json: {"quarter":"2030Q4","change":"G列","topic":"H列","caution":"I列","pdf":"https://drive.google.com/file/d/.../view"}
   quarter is the quarter whose results the issue is about: it moves on with the first issue of March, June, September and December. 已公布 and 预期 in 总览 depend on it.
   Stops when the row count, the tab or the quarter cannot be right, or when the issue is stored already.
3) python3 to_sheet.py --append <work dir> <raw_rows.json>
   once the rows are in the Sheet and checked: adds them to the local copy of 原始数据 (data/raw_rows.json), in the same order as in the Sheet. Refuses an issue that is already there.
4) python3 to_sheet.py --replace <work dir> <raw_rows.json>
   when FactSet publishes a corrected version (A) of an issue that is stored already: read the new PDF with issue.py and run 1) first, with the same --px, --y10 and prices as before.
   --mag: the same periods, but the numbers of the new PDF.
   Lists every number that changed, prints the update_spreadsheet requests that change the same rows of 原始数据 in the Sheet (also saved as <work dir>/replace.json), and changes the local copy the same way.
   So it works only once; to start again, copy data/raw_rows.json of the data folder over the local one. Stops when closing prices, the Treasury yield or 七巨头 would be lost, because then
   they were left out in issue.py or prices.json (--drop at the end if they really have to go).
   The texts of the issue (每周要点, clean/, topics.json, the PDF link) are not touched."""
import sys,os,json,datetime,collections,re
from openpyxl import Workbook
from openpyxl.styles import Font,Alignment
ETF=dict(信息技术='XLK',通信服务='XLC',可选消费='XLY',必需消费='XLP',医疗保健='XLV',金融='XLF',工业='XLI',能源='XLE',原材料='XLB',房地产='XLRE',公用事业='XLU')
FMT={'%':'0.0%','倍':'0.0','美元':'0.00','家':'0','点':'#,##0.00'}
from paths import config
TAB=lambda:config('tabs')['tabs']                 # tab name -> sheetId, from get_spreadsheet
def raw_week(): t=TAB(); return t['原始数据'],t['每周要点']
DAY=datetime.date.fromisoformat
def stored(work):                                 # the rows of all issues in the work folder
    f=os.path.join(work,'..','raw_rows.json')
    if not os.path.exists(f): sys.exit(f'STOP: {f} is missing: <work dir> has to lie in the work folder made by start.sh')
    return json.load(open(f))
def issue(work):                                  # the rows that 1) made
    f=work+'/rows_all.json'
    if not os.path.exists(f): sys.exit(f'STOP: {f} is missing: run to_sheet.py <work dir> <prices.json> first')
    return json.load(open(f))
def quarter(day): m=DAY(day).year*12+DAY(day).month-3; return f'{m//12}Q{m%12//3+1}'      # the quarter that an issue is about: the one two months ago.
ORDER='盈利增速 营收增速 净利率 远期市盈率 盈利超预期幅度 营收超预期幅度 盈利超预期公司占比 营收超预期公司占比 10年期美债收益率 上季末以来变化 业绩指引占比 全年业绩指引公司数 季度业绩指引公司数 已公布业绩公司占比 已公布业绩公司数 收盘价 盈利增速（七巨头对比） 盈利增速（去掉英伟达和美光） 股价（行业ETF） 自下而上每股盈利 财报前后股价平均涨跌 过去12个月市盈率'.split()
SECT=['标普500']+list(ETF)
def place(r):                                     # the order of the rows inside one issue of 原始数据: metric, period, sector; the kinds stay as they come
    return ORDER.index(r[1]) if r[1] in ORDER else 99,'' if r[1]=='股价（行业ETF）' else r[2],SECT.index(r[3]) if r[3] in SECT else 99
PERIOD={'盈利增速':'QY','营收增速':'QY','自下而上每股盈利':'QY','盈利增速（七巨头对比）':'QY','盈利增速（去掉英伟达和美光）':'Y','业绩指引占比':'QF','远期市盈率':'N','过去12个月市盈率':'N','全年业绩指引公司数':'F','上季末以来变化':'S','10年期美债收益率':'D','收盘价':'D','股价（行业ETF）':'C'}
FORM={'Q':r'20\d\dQ[1-4]','Y':r'20\d\d全年','F':'当前财年','N':'(未来|过去)12个月','S':r'自\d+月\d+日','D':r'20\d\d-\d\d-\d\d','C':r'20\d\d-\d\d-\d\d收盘'}
CHARTS='盈利增速 营收增速 净利率 远期市盈率 自下而上每股盈利 盈利超预期公司占比 营收超预期公司占比 业绩指引占比 盈利超预期幅度 营收超预期幅度'.split()
MOVE={'盈利增速':.1,'营收增速':.05,'净利率':.03}; RATIO={'远期市盈率':.2,'自下而上每股盈利':.12,'收盘价':.08}      # normal steps stay below these, apart from about ten lines when a quarter starts or a large company reports
def compare(rows,P,store):
    """CHECK lines: what looks unusual next to the last stored issue"""
    day=rows[0][0]; say=[]; key=lambda r:tuple(r[1:5]); show=lambda v,u:f'{v*100:.1f}%' if u=='%' else f'{v:g}{u}'
    odd=sorted({(r[1],r[2]) for r in rows if not re.fullmatch('|'.join(FORM[c] for c in PERIOD.get(r[1],'Q')),r[2])})
    if odd: sys.exit(f'STOP: periods that no tab reads: {odd}')
    say+=[f'{r[1]} {r[2]} {r[3]} {r[4]} is {show(r[5],r[6])}' for r in rows if r[6]=='%' and not -1<=r[5]<=3]
    days=sorted({r[0] for r in store if r[0]<day})
    if not days: return say
    last=days[-1]; old={key(r):r for r in store if r[0]==last}; n,m=[collections.Counter(k[:2] for k in x) for x in({key(r) for r in rows},old)]
    gone=[f'{x} '+', '.join(b for a,b in m if a==x and (a,b) not in n) for x in CHARTS if any(a==x and (a,b) not in n for a,b in m)]
    if gone: say.append(f'the issue of {last} had these, the new one has not: '+'; '.join(gone)+'. Right if FactSet left out the chart (references/method.md) or if the quarter has moved on; otherwise a chart was not read')
    say+=[f'{a} {b} has {n[a,b]} rows, {c} in the issue of {last}' for (a,b),c in m.items() if a in CHARTS and 0<n[a,b]<c]
    near={(r[1],r[2]) for r in store if r[0] in days[-6:]}; top={}; [top.__setitem__((a,b[4:5]),max(b,top.get((a,b[4:5]),b))) for a,b in m]
    say+=[f'{a} {b} is older than what the last six issues gave: was the title of a chart taught with a wrong period?' for a,b in n if a in CHARTS and PERIOD.get(a,'Q') in('Q','QY') and (a,b) not in near and b<top.get((a,b[4:5]),b)]
    for r in rows:
        o=old.get(key(r)) or (next((x for x in old.values() if x[1]==r[1]),None) if r[1]=='收盘价' else None)
        if o and r[4]=='对比日预期' and re.findall('（(.+?)的预期',r[7])!=re.findall('（(.+?)的预期',o[7]): continue      # another day to compare with
        if o and (r[1] in MOVE and abs(r[5]-o[5])>MOVE[r[1]] or r[1] in RATIO and o[5] and abs(r[5]/o[5]-1)>RATIO[r[1]]): say.append(f'{r[1]} {r[2]} {r[3]} {r[4]}: {show(r[5],r[6])}, {show(o[5],o[6])} in the issue of {last}')
    y0,y1=[next((r[5] for r in x if r[1]=='10年期美债收益率'),None) for x in(old.values(),rows)]
    if y0 and y1 and abs(y1-y0)>.005: say.append(f'10年期美债收益率 {y1:.2%}, {y0:.2%} in the issue of {last}')
    px={}; [px.setdefault(r[2][:10],{}).__setitem__(r[3],r[5]) for r in store if r[1]=='股价（行业ETF）' and r[0]<day]; a=max(px,default=None)
    if a: say+=[f'{s} ({t}) closes at {P[s]} on {P["date"]}, {px[a][s]} on {a}' for s,t in ETF.items() if s in px[a] and abs(P[s]/px[a][s]-1)>.12]
    d=DAY(P['date']); end=datetime.date(d.year,(d.month-1)//3*3+1,1)-datetime.timedelta(1); fits=lambda x:0<=(end-DAY(x)).days<=6      # the last quarter end before the day of the prices
    if P.get('季末') and not fits(P['季末']['date']): sys.exit(f'STOP: 季末 in prices.json is {P["季末"]["date"]}, the last quarter ended on {end}')
    if not P.get('季末') and not any(fits(x) for x in px): say.append(f'no closing prices of the quarter end {end} are stored yet: add 季末 to prices.json')
    return say
def main(work,pf):
    rows=json.load(open(work+'/rows.json')); P=json.load(open(pf)); day=rows[0][0]; D=datetime.date.fromisoformat
    for q,name in((P,pf),(P.get('季末'),pf+' under 季末')):
        miss=[k for k in('date','标普500',*ETF) if q is not None and not q.get(k)]
        if miss: sys.exit(f'STOP: {name} lacks '+', '.join(f'{k} ({ETF[k]})' if k in ETF else k for k in miss))
    assert P['date']<day<=(D(P['date'])+datetime.timedelta(5)).isoformat(),(P['date'],day)
    for q,kind in ((P,'收盘价'),(P.get('季末'),'季末收盘价')):      # the overview reads 收盘价 of the newest issue, so a second set needs another name
        if not q: continue
        D(q['date']); p=q['date']+'收盘'; assert ('股价（行业ETF）',p) not in {(r[1],r[2]) for r in rows}
        rows=rows+[[day,'股价（行业ETF）',p,'标普500',kind,float(q['标普500']),'点','标普500指数收盘价，来自FMP，不是FactSet数据']]
        rows+=[[day,'股价（行业ETF）',p,s,kind,float(q[s]),'美元',t+'收盘价，来自FMP，不是FactSet数据'] for s,t in ETF.items()]
    close=[r[5] for r in rows if r[1]=='收盘价']; px=[r[2] for r in rows if r[1] in('收盘价','10年期美债收益率')]
    if not close or abs(close[0]/P['标普500']-1)>1e-4: print('CHECK: FactSet closing price',close,'FMP',P['标普500'],f'on {P["date"]}. FactSet sometimes uses the close of one trading day earlier: when that one fits, take --px, --y10 and prices.json from that day. Otherwise it is a misprint')
    if set(px)-{P['date']}: sys.exit(f'STOP: issue.py was given --px {px[0]}, prices.json is of {P["date"]}: both have to be the same day')
    k=[(r[1],r[2],r[3],r[4]) for r in rows]; assert len(k)==len(set(k)),[x for x,n in collections.Counter(k).items() if n>1]
    for r in rows: assert r[0]==day and len(r)==8 and isinstance(r[5],(int,float)) and r[6] in FMT,r
    n=collections.Counter(r[1] for r in rows); full=120 if day[5:7]<'04' else 96; want={'盈利增速':full,'营收增速':full,'远期市盈率':35,'盈利超预期公司占比':36,'营收超预期公司占比':36,'净利率':24,'业绩指引占比':48,'自下而上每股盈利':9,'盈利超预期幅度':12,'营收超预期幅度':12,'10年期美债收益率':1,'收盘价':1,'股价（行业ETF）':12,'过去12个月市盈率':3}
    for a,b in want.items():
        if n[a]<b: print(f'CHECK: {a} has {n[a]} rows, a normal issue has {b} or more')
    store=stored(work)
    if any(r[0]==day for r in store): print(f'note: the issue of {day} is stored already. To put a corrected version in its place, go on with --replace, not with --requests')
    say=compare(rows,P,store); [print('CHECK:',x) for x in say[:25]]
    if len(say)>25: print(f'CHECK: … and {len(say)-25} more')
    rows=sorted(rows,key=place)
    wb=Workbook(); ws=wb.active; ws.title='新一期'; f=Font(name='Arial',size=10,color='1F2937')
    for i,r in enumerate(rows,1):
        ws.append([datetime.datetime.fromisoformat(r[0])]+r[1:])
        for c in ws[i]: c.font=f
        ws.cell(i,1).number_format='yyyy-mm-dd'; ws.cell(i,1).alignment=Alignment(horizontal='left',vertical='center'); ws.cell(i,6).number_format='0.00%' if r[1]=='10年期美债收益率' else FMT[r[6]]
    wb.save(work+'/rows.xlsx'); json.dump(rows,open(work+'/rows_all.json','w'),ensure_ascii=False,indent=0)
    print(len(rows),'rows ->',work+'/rows.xlsx'); print('periods:',sorted({r[2] for r in rows if r[1]=='盈利增速'}))
def requests(work,before,tab,wf):
    RAW,WEEK=raw_week(); TABS=set(TAB().values())
    rows=issue(work); n,b,t=len(rows),int(before),int(tab); w=json.load(open(wf)); s=lambda x:{'userEnteredValue':{'stringValue':x}}
    old=stored(work); day=rows[0][0]
    if not old: sys.exit('STOP: no issue is stored yet. Use --append for the first issues, then new_tracker.py')
    last=old[-1][0]; gap=(DAY(day)-DAY(last)).days
    if day<=last: sys.exit(f'STOP: the issue of {day} is not newer than the last stored one, {last}')
    if b!=len(old)+1: sys.exit(f'STOP: 原始数据 should have {len(old)+1} rows before this issue is added ({len(old)} in raw_rows.json and the header), not {b}. If the Sheet really has {b}, it was changed elsewhere: send nothing, find out first')
    if t in TABS: sys.exit(f'STOP: {t} is a tab of the tracker. Give the id of the tab that was just copied into it: that tab is deleted at the end')
    if w['quarter']!=quarter(day): sys.exit(f'STOP: week.json says {w["quarter"]}, the issue of {day} is about {quarter(day)}')
    if gap>8: print(f"CHECK: {gap} days since the last stored issue, {last}. Send this only if FactSet published nothing in between (Author's Note of that issue); an issue that was missed has to go in first",file=sys.stderr)
    serial=(datetime.date.fromisoformat(rows[0][0])-datetime.date(1899,12,30)).days; R=lambda i,a,z,c0,c1:dict(sheetId=i,startRowIndex=a,endRowIndex=z,startColumnIndex=c0,endColumnIndex=c1)
    q=[{'appendDimension':{'sheetId':RAW,'dimension':'ROWS','length':n}},{'copyPaste':{'source':R(t,0,n,0,8),'destination':R(RAW,b,b+n,0,8),'pasteType':'PASTE_NORMAL'}},{'setBasicFilter':{'filter':{'range':R(RAW,0,b+n,0,8)}}},{'deleteSheet':{'sheetId':t}},
       {'insertDimension':{'range':{'sheetId':WEEK,'dimension':'ROWS','startIndex':4,'endIndex':5},'inheritFromBefore':False}},{'copyPaste':{'source':R(WEEK,5,6,0,10),'destination':R(WEEK,4,5,0,10),'pasteType':'PASTE_NORMAL'}},
       {'updateCells':{'start':{'sheetId':WEEK,'rowIndex':4,'columnIndex':0},'rows':[{'values':[{'userEnteredValue':{'numberValue':serial}},s(w['quarter'])]}],'fields':'userEnteredValue'}},
       {'updateCells':{'start':{'sheetId':WEEK,'rowIndex':4,'columnIndex':6},'rows':[{'values':[s(w['change']),s(w['topic']),s(w['caution'])]}],'fields':'userEnteredValue'}},
       {'updateCells':{'start':{'sheetId':WEEK,'rowIndex':4,'columnIndex':9},'rows':[{'values':[{**s('打开PDF'),'userEnteredFormat':{'textFormat':{'link':{'uri':w['pdf']}}}}]}],'fields':'userEnteredValue,userEnteredFormat.textFormat.link'}}]
    print(json.dumps(q,ensure_ascii=False))
def append(work,store):
    rows=issue(work); old=json.load(open(store)); day=rows[0][0]; last=old[-1][0] if old else day[:4]+'-00'
    if day<=last: sys.exit(f'STOP: {day} is not newer than the last issue in {store}, {last}')
    gap=(DAY(day)-DAY(last)).days if old else 0
    if gap>8: print(f'CHECK: {gap} days since the last stored issue, {last}. Right only if FactSet published nothing in between (see the Author\'s Note of that issue); otherwise an issue is missing')
    json.dump(old+rows,open(store,'w'),ensure_ascii=False,separators=(',',':')); print(len(old),'+',len(rows),'=',len(old)+len(rows),'rows in',store,'(the Sheet has one more, its header)')
def replace(work,store,drop=None):
    RAW,_=raw_week()
    new=issue(work); rows=json.load(open(store)); day=new[0][0]; at=[i for i,r in enumerate(rows) if r[0]==day]
    assert at,f'{day} is not in {store}: a new issue is added with 2) and 3)'
    assert at==list(range(at[0],at[-1]+1)),f'the rows of {day} do not stand together in {store}'
    key=lambda r:tuple(r[1:5]); name=lambda r:' '.join(str(x) for x in r[1:5]); N={key(r):r for r in new}; O={key(rows[i]):i for i in at}; q=[]
    cell=lambda v,f=None:{'userEnteredValue':{'numberValue':v} if isinstance(v,(int,float)) else {'stringValue':v},**({'userEnteredFormat':{'numberFormat':{'type':'NUMBER','pattern':f}}} if f else {})}
    start=lambda i,c:{'sheetId':RAW,'rowIndex':i+1,'columnIndex':c}                                # row i of the local copy is row i+2 of the Sheet: the Sheet has a header
    for i in at:
        n=N.get(key(rows[i])); o=rows[i]
        if n is None or n[5:]==o[5:]: continue
        if n[5]!=o[5]: print(f'原始数据!F{i+2} {name(o)}: {o[5]} -> {n[5]}')
        q.append({'updateCells':{'start':start(i,5),'rows':[{'values':[cell(x) for x in n[5:]]}],'fields':'userEnteredValue'}}); rows[i]=n
    gone=[i for k,i in O.items() if k not in N]; more=[r for r in new if key(r) not in O]; own=[name(rows[i]) for i in gone if rows[i][1] in('股价（行业ETF）','10年期美债收益率','盈利增速（七巨头对比）')]
    if own and drop!='--drop': sys.exit(f'STOP: these rows of {day} would be lost: {"; ".join(own[:8])}{" …" if len(own)>8 else ""}. Give the same --px and --y10 to issue.py, --mag for the same periods with the numbers of the new PDF, and the same prices.json (with 季末 if the issue has it) as the first time, then run to_sheet.py 1) and this again. Nothing was changed')
    for i in sorted(gone,reverse=True):
        print(f'原始数据 row {i+2} goes: {name(rows[i])} {rows[i][5]}'); q.append({'deleteDimension':{'range':{'sheetId':RAW,'dimension':'ROWS','startIndex':i+1,'endIndex':i+2}}}); del rows[i]
    if more:
        p=at[-1]-len(gone); assert p>at[0]                                                            # before the last row of the issue, so that the new rows lie inside the filter
        for r in more: print('new row:',name(r),r[5])
        q+=[{'insertDimension':{'range':{'sheetId':RAW,'dimension':'ROWS','startIndex':p+1,'endIndex':p+1+len(more)},'inheritFromBefore':True}},
            {'updateCells':{'start':start(p,0),'rows':[{'values':[cell((datetime.date.fromisoformat(r[0])-datetime.date(1899,12,30)).days,'yyyy-mm-dd')]+[cell(x) for x in r[1:5]]+[cell(r[5],'0.00%' if r[1]=='10年期美债收益率' else FMT[r[6]])]+[cell(x) for x in r[6:]]} for r in more],'fields':'userEnteredValue,userEnteredFormat.numberFormat'}}]
        rows[p:p]=more
    if not q: print('nothing changed in',day); return
    json.dump(q,open(work+'/replace.json','w'),ensure_ascii=False); json.dump(rows,open(store,'w'),ensure_ascii=False,separators=(',',':'))
    print(f'{day}: {len(rows)} rows in {store} now. Requests for the Sheet (also in {work}/replace.json):'); print(json.dumps(q,ensure_ascii=False))
if __name__=='__main__':
    a=sys.argv; requests(*a[2:6]) if a[1]=='--requests' else append(*a[2:4]) if a[1]=='--append' else replace(*a[2:5]) if a[1]=='--replace' else main(a[1],a[2])
