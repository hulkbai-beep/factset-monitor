"""Invented issues for the tests: the shape of the rows that issue.py and to_sheet.py write, with random numbers. Nothing in here comes from FactSet."""
import random,datetime as dt
SECT=['信息技术','通信服务','可选消费','必需消费','医疗保健','金融','工业','能源','原材料','房地产','公用事业']; ALL=['标普500']+SECT
END={1:'3月31日',2:'6月30日',3:'9月30日',4:'12月31日'}
def q_of(n): return f'{n//4}Q{n%4+1}'
def issues(first='2030-02-01',weeks=46,seed=7):
    rnd=random.Random(seed); d0=dt.date.fromisoformat(first); base={}; px={s:100+10*i for i,s in enumerate(ALL)}; out=[]; seen=set()
    def g(p,s): return base.setdefault((p,s),rnd.uniform(-.1,.4))
    for k in range(weeks):
        d=d0+dt.timedelta(7*k); day=d.isoformat(); R=[]; add=lambda *r:R.append([day,*r]); r6=lambda x:round(x,3)
        n=d.year*4+(d.month-1)//3; report=n-1; qs=[q_of(report),q_of(n)] if d.day>7 or d.month%3!=1 else [q_of(report)]
        ys=[d.year,d.year+1]+([d.year-1] if d.month<4 else []); comp=END[(n-1)%4+1]
        for p in qs+[f'{y}全年' for y in ys]:
            for s in ALL:
                base[p,s]=g(p,s)+rnd.uniform(-.01,.012); v=r6(base[p,s])
                add('盈利增速',p,s,'本期',v,'%','第1页图表'); add('盈利增速',p,s,'对比日预期',r6(v-.01-.001*len(s)),'%',f'第1页图表（{comp}的预期）'); add('营收增速',p,s,'本期',r6(v/2),'%','第1页图表'); add('营收增速',p,s,'对比日预期',r6(v/2-.01),'%',f'第1页图表（{comp}的预期）')
        for i,s in enumerate(ALL):
            px[s]=round(px[s]*(1+rnd.uniform(-.02,.022)),2)
            for c,x in(('本期',rnd.uniform(-1,1)),('5年均值',0),('10年均值',-1)): add('远期市盈率','未来12个月',s,c,round(15+i+x,1),'倍','第2页图表')
            add('净利率',qs[0],s,'本期',r6(.1+.01*i),'%','第3页图表'); add('净利率',qs[0],s,'去年同期',r6(.09+.01*i),'%','第3页图表')
            add('盈利超预期幅度',qs[0],s,'本期',r6(.01*i-.02),'%','第4页图表'); add('营收超预期幅度',qs[0],s,'本期',r6(.005*i-.01),'%','第4页图表')
            for m in('盈利超预期公司占比','营收超预期公司占比'):
                for c,x in(('高于预期',.7),('符合预期',.1),('低于预期',.2)): add(m,qs[0],s,c,x,'%','第5页图表')
            for p in(qs[-1],'当前财年'):
                for c,x in(('正面',.4),('负面',.6)): add('业绩指引占比',p,s,c,x,'%','第6页图表')
        w=(d-dt.date(d.year,(d.month-1)//3*3+1,1)).days/7; add('已公布业绩公司占比',q_of(report),'标普500','本期',round(min(1,max(.02,(w-1)/6)),2),'%','第1页正文')
        for y in range(d.year-1,d.year+3): add('自下而上每股盈利',f'{y}全年','标普500','本期',round(100*1.1**(y-d0.year)+k*.1,2),'美元','第7页图表')
        for i in range(n-1,n+4): add('自下而上每股盈利',q_of(i),'标普500','本期',round(25*1.02**(i-n)+k*.02,2),'美元','第7页图表')
        for s,c,x in(('标普500','本期',20.5),('标普500','5年均值',21.5),('标普500','10年均值',19.5)): add('过去12个月市盈率','过去12个月',s,c,x,'倍','第2页正文')
        p=(d-dt.timedelta(1)).isoformat(); add('收盘价',p,'标普500','本期',px['标普500'],'点','第1页正文'); add('10年期美债收益率',p,'市场','本期',round(.04+rnd.uniform(-.001,.001),4),'%','测试')
        add('全年业绩指引公司数','当前财年','标普500','负面',120+k%9,'家','第1页正文'); add('全年业绩指引公司数','当前财年','标普500','正面',130,'家','第1页正文')
        if k%6==0: add('盈利增速（七巨头对比）',qs[0],'七巨头','本期',.2,'%','专题文章'); add('盈利增速（七巨头对比）',qs[0],'其余493家','本期',.1,'%','专题文章')
        if k%6==2: add('盈利增速（去掉英伟达和美光）',f'{d.year+1}全年','标普500','本期',.15,'%','第1页正文')
        for s in ALL: add('股价（行业ETF）',p+'收盘',s,'收盘价',px[s],'点' if s=='标普500' else '美元','测试')
        e=dt.date(d.year,(d.month-1)//3*3+1,1)-dt.timedelta(1)
        if e not in seen:
            seen.add(e)
            for s in ALL: add('股价（行业ETF）',e.isoformat()+'收盘',s,'季末收盘价',round(px[s]*.98,2),'点' if s=='标普500' else '美元','测试')
        out.append(R)
    return out
def rows(*a,**k): return [r for i in issues(*a,**k) for r in i]
