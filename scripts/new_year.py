"""Open the yearly tab of the next year, for example 2032全年, in the issue in which 参数和说明 B10 and B11 move on (April). Prints requests for update_spreadsheet.

1) python3 new_year.py 2032 <sheetId of 2031全年> <its index> <number of columns of 图表数据>        all three from get_spreadsheet, field sheets.properties
   Copies the tab of the year before behind it, sets the year, writes 最新 for 年末 and 年初以来 for 全年 while the year is running, gives the new tab its own chart data in new columns
   at the right end of 图表数据 (the old tab keeps its own) and empties every cell that is written by hand (HAND). Prints the command for the second step.
2) python3 new_year.py 2032 --charts <first column of the new chart data> <4 chart ids>
   The four charts of the new tab get the new data and titles. The ids: get_spreadsheet with the range '2032全年'!A1:Z140 and the field sheets.charts. Give them in this order, by their titles after the copy:
   每一期的预测, 2031全年 年初的预期和年末, 2032全年 年初的预期和年末, 上调或下调了多少.
   Then write the texts of the new tab by hand.
3) python3 new_year.py 2032 --end <first column of its chart data> <4 chart ids> <export>.xlsx        in the last issue of the year, with an export made after that issue is in the Sheet:
   puts 年末 and 全年 back into title, headings, sentences and chart titles (also 年末 for 最新 in the texts written by hand: read columns L and I again afterwards), and writes the revisions of that day (K70:K81) into the formulas as the number to use later. Without that number column K would be empty
   and A6 an error from January on, when the first issue of the year leaves the 12-month window of 板块修正."""
import sys,json,re
from openpyxl.utils import get_column_letter as COL,column_index_from_string as NUM
HAND='L12:L23 L51:L62 L70:L81 D107:D107 D108:D119 E109:E119 L108:L119 I125:I132'.split()        # texts and numbers that only fit the old year; the same cells as in references/weekly.md
from paths import config
C=config('tabs')['tabs']['图表数据']                                                                                      # 图表数据; the chart data of the first yearly tab stand in Y:AD
def rng(sid,a1):
    m=re.fullmatch(r'([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?',a1); return dict(sheetId=sid,startRowIndex=int(m[2])-1,endRowIndex=int(m[4] or m[2]),startColumnIndex=NUM(m[1])-1,endColumnIndex=NUM(m[3] or m[1]))
def fill(sid,a1,v):                               # one value for all cells; formulas move along from cell to cell; None empties
    k='formulaValue' if isinstance(v,str) and v[0]=='=' else 'stringValue' if isinstance(v,str) else 'numberValue'
    return {'repeatCell':{'range':rng(sid,a1),'cell':{} if v is None else {'userEnteredValue':{k:v}},'fields':'userEnteredValue'}}
def words(y,n,end,days=None):
    """headings and sentences: in a running year they speak of the newest issue, at the end of the year of 年末. days: first and last issue of the revisions, only at the end of the year"""
    swap=lambda a,b,**where:{'findReplace':{'find':a,'replacement':b,'matchCase':True,'includeFormulas':True,**where}}; q=[]
    for a1,run,done in(('A3:A4','按最新一期，跑赢它的有','年末跑赢它的有'),('A6','年初以来，分析师把','分析师把'),('A6','年的盈利预测"','年的盈利预测全年"'),(None,'最新一期','年末那期'),(None,'最新','年末')):
        q.append(swap(*((run,done) if end else (done,run)),**({'range':rng(n,a1)} if a1 else {'sheetId':n})))
    T={'A1':'=$B$7&"年'+('全年回顾"' if end else '到目前为止"'),'A9':f'一、{y}全年的盈利增速：年初的预期和'+('年末' if end else '最新的预期')+'比（绿色 = 高于同一列的标普500）','A67':f'三、{y+1}全年的盈利增速：分析师的预期这一年怎么变（绿色 = 高于同一列的标普500）',
       'K68':'盈利预测\n全年上调\n或下调' if end else '盈利预测\n年初以来\n上调或下调','B106':'板块ETF\n全年涨跌' if end else '板块ETF\n年初以来\n涨跌','K106':f'{y+1}年\n盈利预测\n'+('全年修正' if end else '修正'),
       'H124':'全年变化' if end else '年初以来变化',
       'A134':'“年初”是当年第一期，4月初、7月初、10月初是当季的第一期'+('' if end else '，还没有到的空着')+'。第三部分只用给出次年增速的那几期，所以日期可能和第一部分不同。“跑赢名单有没有变”只比较年初和'+('年末' if end else '最新')+'两期。',
       'A135':'第四部分的“按FactSet的图推算”，是从FactSet散点图里量出'+('四个季度的' if end else '年初以来各段的')+'涨跌幅再连乘，误差约1个百分点，所以只写整数，不会自动更新。',
       'A136':f'“盈利预测{"全年" if end else "年初以来"}上调或下调”取自“板块修正”页，算法见“参数和说明”。'+(f'以后滚动窗口不再包含{days[0].month}月{days[0].day}日，就改用写在公式里的数字（截至{days[1].month}月{days[1].day}日）。' if end else '')}
    return q+[fill(n,a,t) for a,t in T.items()]
def revision(n,numbers):
    """K70:K81: how much the forecast for the next year was revised from the first to the last issue. numbers: what to show when the first issue is no longer in the window ("" while the year is running)"""
    f=lambda r:f"=IFERROR(INDEX('板块修正'!$P$8:$AA$60,MATCH($F$69,'板块修正'!$A$8:$A$60,0),MATCH($A{r},'板块修正'!$P$7:$AA$7,0))/INDEX('板块修正'!$P$8:$AA$60,MATCH($B$69,'板块修正'!$A$8:$A$60,0),MATCH($A{r},'板块修正'!$P$7:$AA$7,0))-1,"
    return [fill(n,'K70:K81',f(70)+'"")')] if numbers is None else [fill(n,f'K{r}',f(r)+f'{v})') for r,v in zip(range(70,82),numbers)]
def today(y,xlsx):
    """the revisions and their first and last issue as the export shows them"""
    import openpyxl,datetime as dt
    ws=openpyxl.load_workbook(xlsx,data_only=True)[f'{y}全年']; v=[ws.cell(r,11).value for r in range(70,82)]; days=[ws['B69'].value,ws['F69'].value]
    if not all(type(x) in(int,float) for x in v) or not all(isinstance(d,dt.datetime) and d.year==y for d in days): sys.exit(f'{y}全年 K70:K81 must show 12 numbers and B69 and F69 two issues of {y} in the export; they show {v} and {days}. If the first issue of {y} has left the window, take the numbers from an older export')
    if days[1].month<11: sys.exit(f'the last issue with a number for {y+1} is of {days[1]:%Y-%m-%d}: --end is for the last issue of the year')
    return [round(x,3) for x in v],days
def specs(y,sid,first,end):
    """the four charts of a yearly tab, as they are in the Sheet"""
    rgb=lambda c:{'rgbColor':dict(zip(('red','green','blue'),c))}; src=lambda s,r0,r1,c:{'sourceRange':{'sources':[dict(sheetId=s,startRowIndex=r0,endRowIndex=r1,startColumnIndex=c,endColumnIndex=c+1)]}}
    navy,blue,grey=(.12156863,.21960784,.36862746),(.14509805,.49019608,.8745098),(.72156864,.74509805,.78039217); f0={'fontFamily':'Arial','bold':True,'fontSize':12}
    def chart(title,kind,s,r0,r1,dom,series,legend,head,**more):
        ax=[{'position':'BOTTOM_AXIS','viewWindowOptions':{}},{'position':'LEFT_AXIS','viewWindowOptions':{}}]
        ser=[{'series':src(s,r0,r1,c),'targetAxis':'LEFT_AXIS','colorStyle':rgb(k),**({'lineStyle':{'type':'SOLID','width':2}} if kind=='LINE' else {}),**x} for c,k,x in series]
        return {'title':title,'titleTextFormat':f0,'fontName':'Arial','hiddenDimensionStrategy':'SHOW_ALL','basicChart':{'chartType':kind,'legendPosition':legend,'axis':ax,'domains':[{'domain':src(s,r0,r1,dom)}],'series':ser,'headerCount':head,**more}}
    late='年末' if end else '最新的预期'; label={'dataLabel':{'type':'DATA','placement':'OUTSIDE_END','textFormat':{'fontFamily':'Arial','fontSize':9,'foregroundColorStyle':rgb((.2,.22745098,.27450982))}}}
    return [chart(f'{y}全年盈利增速：每一期的预测','LINE',C,3,57,first,[(first+1+i,k,{}) for i,k in enumerate([navy,blue,(.95686275,.44705883,.18431373),(0,.72156864,.5803922),(.94509804,.6509804,0)])],'TOP_LEGEND',1,interpolateNulls=True),
            chart(f'{y}全年盈利增速：年初的预期和{late}','COLUMN',sid,9,23,0,[(1,grey,{}),(5,blue,{})],'TOP_LEGEND',2),chart(f'{y+1}全年盈利增速：年初的预期和{late}','COLUMN',sid,67,81,0,[(1,grey,{}),(5,blue,{})],'TOP_LEGEND',2),
            chart(f'{y+1}年盈利预测：{"全年" if end else "年初以来"}上调或下调了多少','COLUMN',sid,67,81,0,[(10,blue,label)],'NO_LEGEND',2)]
def open_tab(y,old,index,wide):
    n=y*100000+1; new=f'{y}全年'; a,b,z=COL(wide+2),COL(wide+3),COL(wide+7); R="'原始数据'!"; Y=f"'{new}'!$B$7"                          # one column stays free
    q=[{'duplicateSheet':{'sourceSheetId':old,'insertSheetIndex':index+1,'newSheetId':n,'newSheetName':new}},fill(n,'B7',y),fill(n,'C7',f'这一页留在{y}年，年份不用改。{y+1}年的一页从{y+1}年4月起另外加。')]+[fill(n,x,None) for x in HAND]
    for c,k,m,d,before in(('D','E',3,31,'12月31日'),('F','G',6,30,'3月31日'),('H','I',9,30,'6月30日'),('J','K',12,31,'9月30日')):                # headings of the quarters: a quarter for which nothing was given yet has none
        q+=[fill(n,c+'49',f'=IF({c}50="","还没有给",IF({c}50<=DATE($B$7,{m},{d}),"{before}"&CHAR(10)&"的预期","季末时"&CHAR(10)&"的预期"))'),
            fill(n,k+'49',f'=IF({c}50="","还没有给",IF({c}50<=DATE($B$7,{m},{d}),"最新"&CHAR(10)&"的预期",IF({c}50<DATE($B$7,{m},1)+75,"到目前"&CHAR(10)&"（含预期）","结果")))')]
    q+=revision(n,None)+words(y,n,False)
    q+=[{'appendDimension':{'sheetId':C,'dimension':'COLUMNS','length':7}},{'copyPaste':{'source':rng(C,'Y3:AD57'),'destination':rng(C,f'{a}3:{z}57'),'pasteType':'PASTE_FORMAT'}},
        {'copyPaste':{'source':rng(C,'Y4:AD4'),'destination':rng(C,f'{a}4:{z}4'),'pasteType':'PASTE_NORMAL'}},fill(C,a+'3',f'={Y}&"全年盈利增速，每一期的预测"'),
        fill(C,a+'5',f'=IFERROR(SORT(UNIQUE(FILTER({R}$A:$A,{R}$A:$A>=DATE({Y},1,1),{R}$A:$A<=DATE({Y},12,31)))),"")'),
        fill(C,f'{b}5:{z}57',f'=IF(${a}5="",,IFERROR(AVERAGEIFS({R}$F:$F,{R}$A:$A,${a}5,{R}$B:$B,"盈利增速",{R}$C:$C,{Y}&"全年",{R}$D:$D,{b}$4,{R}$E:$E,"本期"),))')]
    print(f'new tab {new}, sheetId {n}; its chart data in 图表数据 {a}:{z}. When these requests are sent: python3 new_year.py {y} --charts {a} <4 chart ids>',file=sys.stderr); return q
if __name__=='__main__':
    a=sys.argv[1:]; form=a[1] if len(a)>1 else ''
    if len(a)==4 and form.isdigit(): q=open_tab(*map(int,a))
    elif (form,len(a)) in(('--charts',7),('--end',8)):
        y,end=int(a[0]),form=='--end'; n=y*100000+1; v,days=today(y,a[7]) if end else (None,None)
        q=(words(y,n,True,days)+revision(n,v) if end else [])+[{'updateChartSpec':{'chartId':int(i),'spec':s}} for i,s in zip(a[3:7],specs(y,n,NUM(a[2])-1,end))]
    else: print(__doc__); sys.exit(1)
    print(json.dumps(q,ensure_ascii=False))
