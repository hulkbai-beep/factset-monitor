"""The report as .docx (and .txt), built from an export of the Sheet. Upload the first one to Drive as a Google Doc; afterwards doc_diff.py says what to change in the live Doc, so its link stays the same.

  python3 build_report.py <sheet export.xlsx> <out.docx>

Tables and the sentences with names and numbers of the sectors are worked out from the Sheet. What only a reader of the issues can write comes from ../report.json and ../topics.json (yours, not in this repository):
  report.json  {"conclusion":[{"text":"...","issue":"2031-01-10"}], "chapters":[{"title":"...","paras":[{"text":"...","issue":"2031-01-10"}]}], "limits":["..."]}
  topics.json  {"2031-01-10":[["title of the topic","digest in your own words"], ...], ...}
"issue" is the issue that a paragraph takes its numbers from; check_quotes.py looks them up there. **bold** and [text](https://...) work in all texts.
Facts only: no advice to buy or sell, no price targets or ratings, no guessed causes, no long quotes from FactSet."""
import sys,re
from docx import Document
from docx.shared import Pt,Inches,RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.enum.table import WD_TABLE_ALIGNMENT,WD_CELL_VERTICAL_ALIGNMENT as VA
from docx.oxml.ns import qn
from docx.oxml import OxmlElement as OE
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from paths import load as private
from doc_data import load,SECT,ALL
INK,GREY,NAVY,LINK,GREEN,AMBER='1F2937','5B6472','1F3A5F','1155CC','0B6B1A','7A5200'; FONT='Noto Sans SC'      # in Google Docs' font list; Docs gives it a line of 1.88 em, so line spacing is set below 1
P=lambda v:'' if v is None else f'{v*100:.1f}%'
S=lambda v:'' if v is None else ('+' if round(v*100,1)>0 else '')+f'{round(v*100,1)+0:.1f}%'
N1=lambda v:'' if v is None else ('+' if round(v,1)>0 else '')+f'{round(v,1)+0:.1f}'
cn=lambda d:f'{int(d[:4])}年{int(d[5:7])}月{int(d[8:10])}日'
per=lambda p:p[:4]+'年'+('全年' if p.endswith('全年') else '一二三四'[int(p[5])-1]+'季度')
class Doc:
    def __init__(s):
        s.d=Document(); s.log=[]; sec=s.d.sections[0]; sec.page_width,sec.page_height=Inches(8.5),Inches(11)
        for a,v in(('left_margin',1),('right_margin',1),('top_margin',.65),('bottom_margin',.65)): setattr(sec,a,Inches(v))
        st=s.style; st('Normal',10.5,after=6,line=.79); st('Title',22,NAVY,True,after=4,line=.72); st('Heading 1',16,NAVY,True,before=12,after=4,line=.75,keep=True); st('Heading 2',12.5,INK,True,before=10,after=3,line=.78,keep=True)
        st('Heading 3',11,INK,True,before=8,after=1,line=.78,keep=True); st('Caption',9.5,INK,True,before=6,after=4,line=.78,keep=True); st('List Bullet',10.5,after=2.5,line=.79)
    def style(s,n,size,color=INK,bold=False,before=0,after=0,line=1.0,keep=False):
        x=s.d.styles[n]; rpr=x.element.get_or_add_rPr(); f=rpr.find(qn('w:rFonts'))
        if f is None: f=OE('w:rFonts'); rpr.insert(0,f)
        for k in list(f.attrib): del f.attrib[k]
        for k in('ascii','hAnsi','eastAsia','cs'): f.set(qn('w:'+k),FONT)
        x.font.size=Pt(size); x.font.color.rgb=RGBColor.from_string(color); x.font.bold=bold; x.font.italic=False
        q=x.paragraph_format; q.space_before,q.space_after,q.line_spacing,q.keep_with_next=Pt(before),Pt(after),line,keep
        for k in('w:pBdr','w:contextualSpacing'):
            b=x.element.pPr.find(qn(k)) if x.element.pPr is not None else None
            if b is not None: x.element.pPr.remove(b)
    def rich(s,p,text,size=None,color=None):
        s.log.append(text)
        for t in re.split(r'(\*\*.+?\*\*|\[[^\]]+\]\(https?://[^)]+\))',text):
            if not t: continue
            m=re.match(r'\[([^\]]+)\]\((.+)\)',t); r=p.add_run(m[1] if m else t.strip('*') if t.startswith('**') else t)
            if t.startswith('**'): r.bold=True
            if size: r.font.size=Pt(size)
            if color: r.font.color.rgb=RGBColor.from_string(color)
            if m:
                h=OE('w:hyperlink'); h.set(qn('r:id'),p.part.relate_to(m[2],RT.HYPERLINK,is_external=True)); r.font.color.rgb=RGBColor.from_string(LINK); r.font.underline=True; h.append(r._r); p._p.append(h)
        return p
    def para(s,t): return s.rich(s.d.add_paragraph(),t)
    def note(s,t): return s.rich(s.d.add_paragraph(),t,9,GREY)
    def bul(s,t): return s.rich(s.d.add_paragraph(style='List Bullet'),t)
    def cap(s,t): return s.rich(s.d.add_paragraph(style='Caption'),t)
    def h(s,t,n=1): s.log.append('#'*n+' '+t); return s.d.add_heading(t,n)
    def table(s,head,rows,widths,green=lambda r,c:False,yellow=lambda r,c:False,bold=lambda r,c:False):
        t=s.d.add_table(rows=0,cols=len(head)); t.alignment=WD_TABLE_ALIGNMENT.LEFT; t.autofit=False; pr=t._tbl.tblPr; bd=OE('w:tblBorders'); mar=OE('w:tblCellMar')
        for k in('top','bottom','insideH'):
            e=OE('w:'+k); [e.set(qn('w:'+a),v) for a,v in(('val','single'),('sz','4'),('space','0'),('color','D5DAE1'))]; bd.append(e)
        for k,v in(('top',20),('left',70),('bottom',20),('right',70)): e=OE('w:'+k); e.set(qn('w:w'),str(v)); e.set(qn('w:type'),'dxa'); mar.append(e)
        pr.append(bd); pr.append(mar)
        for ri,row in enumerate([head]+rows):
            s.log.append(' | '.join(str(x).replace('\n',' ') for x in row)); cells=t.add_row().cells; tr=t.rows[-1]._tr.get_or_add_trPr(); tr.append(OE('w:cantSplit'))
            if ri==0: tr.append(OE('w:tblHeader'))
            for ci,v in enumerate(row):
                c=cells[ci]; c.width=Inches(widths[ci]); c.vertical_alignment=VA.CENTER; p=c.paragraphs[0]; p.paragraph_format.space_after=Pt(0); p.paragraph_format.line_spacing=.73; p.alignment=A.LEFT if ci==0 else A.RIGHT; p.paragraph_format.keep_with_next=ri<len(rows)
                r=p.add_run(str(v)); r.font.size=Pt(9); g,y=ri and green(ri-1,ci),ri and yellow(ri-1,ci); r.bold=bool(ri==0 or g or bold(ri-1,ci)); fill='E8EEF7' if ri==0 else 'DDF3E0' if g else 'FFF1D0' if y else None
                if g or y: r.font.color.rgb=RGBColor.from_string(GREEN if g else AMBER)
                if fill: x=OE('w:shd'); [x.set(qn('w:'+a),v) for a,v in(('val','clear'),('color','auto'),('fill',fill))]; c._tc.get_or_add_tcPr().append(x)
        p=s.d.add_paragraph(); p.paragraph_format.space_after=Pt(0); p.paragraph_format.line_spacing=Pt(6)
def build(xlsx,out):
    D=load(xlsx); N=private('report.json',{}); T=private('topics.json',{}); g,gate,Y1,Y2=D['g'],D['gate'],*D['years']; SP='标普500'; now=max(D['idx']); cfg=private('config.json',{}); R=Doc()
    over=lambda v:sorted((s for s in SECT if v[s]>v[SP]),key=lambda s:-v[s]); names=lambda x:'、'.join(x) or '没有'; lim2,lim3=D['limits']
    beat=lambda p,v,state:f'**{per(p)}（{state}）：** 标普500增长{P(v[SP])}，高于它的有{len(over(v))}个板块'+('：'+'、'.join(f'{s}（{P(v[s])}）' for s in over(v)) if over(v) else '')+'。'
    R.log.append('# FactSet 标普500追踪报告'); R.d.add_paragraph('FactSet 标普500追踪报告',style='Title')
    R.note(f'数据截至{cn(now)}的FactSet Earnings Insight。“跑赢”指盈利同比增速高于标普500，不是股价涨得更多。只供个人参考，不是买卖建议。'+(f'全部数字在[追踪表](https://docs.google.com/spreadsheets/d/{cfg["sheet_id"]}/edit)里。' if cfg.get('sheet_id') else ''))
    R.h('结论'); three=[s for s in SECT if gate[s]['n']==3]
    for p,v,st in zip(D['four'][-2:],D['four_v'][-2:],D['four_state'][-2:]): R.bul(beat(p,v,st))
    R.bul(beat(Y2,g['Y2'],'预期')); R.bul('**三关都明确通过的板块：** '+names(three)+'。'); [R.bul(x['text']) for x in N.get('conclusion',[])]
    R.h('哪些板块的盈利增速跑赢标普500'); vs=D['four_v']+[g['Y1'],g['Y2']]; st=D['four_state']+D['year_state']
    R.cap('表1 盈利同比增速（绿色 = 高于同一列的标普500）')
    R.table(['板块']+[f'{p}\n{x}' for p,x in zip(D['four']+[Y1,Y2],st)]+['四季里\n跑赢几季'],[[s]+[P(v[s]) for v in vs]+['' if s==SP else D['four_n'][s]] for s in ALL],[1.1]+[.8]*6+[.6],green=lambda r,c:0<c<7 and vs[c-1][ALL[r]]>vs[c-1][SP],bold=lambda r,c:r==0)
    R.h('季度结果和季末时的预期')
    told=[q for q,x in zip(D['four'],D['four_state']) if x!='预期'][-2:]; n=1
    for q in told:
        z=D['season'][q]; n+=1; R.cap(f'表{n} {per(q)}：季末时的预期和目前的数字')
        R.table(['板块','季末时的预期','目前的数字','高出（百分点）'],[[s,P(z[s]['est']),P(z[s]['act']),N1(z[s]['diff'])] for s in ALL],[1.6,1.6,1.6,1.6],green=lambda r,c:c==2 and z[ALL[r]]['act']>z[SP]['act'],bold=lambda r,c:r==0)
    R.h(f'{per(Y2)}的预测：增速、修正、估值')
    R.para(f'第一关是增速高于标普500；第二关是过去13周上调至少{lim2*100:g}%，而且4周没有下调；第三关是远期市盈率没有比自己的5年和10年均值高出{lim3*100:g}%以上。这是筛选的办法，不是买卖建议。')
    R.cap(f'表{n+1} 三关'); f=lambda s:[s,P(gate[s]['y2']),gate[s]['k1'],S(gate[s]['r4'] or 0),S(gate[s]['r13'] or 0),gate[s]['k2'],f"{gate[s]['pe']:.1f}",S(gate[s]['gap']) if isinstance(gate[s]['gap'],float) else '',gate[s]['k3'],'' if s==SP else gate[s]['n']]
    G=[f(s) for s in ALL]; R.table(['板块','增速','第一关','4周修正','13周修正','第二关','远期市盈率','比5年均值','第三关','通过几关'],G,[1.0]+[.61]*9,green=lambda r,c:G[r][c]=='通过' or c==9 and G[r][c]==3,yellow=lambda r,c:G[r][c]=='存疑',bold=lambda r,c:r==0)
    R.note('修正不是两期报告相减：FactSet会重算以前的预期，重算的部分已经扣掉，算法在追踪表“参数和说明”页。')
    xd,xv=D['ex']; X=lambda v:f'{v:+.1f}' if isinstance(v,(int,float)) else str(v or '')
    more=sorted((s for s in SECT if gate[s]['x1']=='通过' and gate[s]['k1']!='通过'),key=lambda s:-gate[s]['y2'])
    R.para('下面三列只作参考，不计入通过几关。'+(f'第一列把第一关的标准换成标普500剔除英伟达和美光以后的增速，也就是{P(xv)}（{cn(xd)}那期{"" if xd==now else "，最新一期没有给"}）。'+('按这个标准，另外还会通过第一关的是'+'、'.join(f"{s}（{P(gate[s]['y2'])}）" for s in more)+'。' if more else '按这个标准，通过第一关的板块没有增加。')+'板块增速没有剔除这两家公司，信息技术的增速仍然包含它们。' if xd else f'第一列要用标普500剔除英伟达和美光以后的{per(Y2)}增速，FactSet还没有给过。')+'后两列是和标普500的差，单位是百分点：修正为正，说明比大盘上调得多；估值为正，说明和自己的5年均值比，这个板块比大盘贵。')
    R.cap(f'表{n+1}（续） 三列参考，不计入通过几关（绿色 = 通过）'); G2=[[s,gate[s]['x1'] if s!=SP else '对照' if xd is None else P(xv),X(gate[s]['x13']),X(gate[s]['xpe'])] for s in ALL]
    R.table(['板块','去掉英伟达和美光，\n过第一关吗','13周修正比\n标普500多','估值偏离比\n标普500高'],G2,[1.6]*4,green=lambda r,c:c==1 and G2[r][1]=='通过',bold=lambda r,c:r==0)
    R.h('标普500每一期的主要数字'); ds=sorted(D['idx'])[-13:]
    R.cap(f'表{n+2} 最近{len(ds)}期'); keys=['收盘价（点）','远期市盈率','10年期美债','次年每股盈利（美元）']; show=lambda k,v:'' if v is None else f'{v:,.0f}' if k==keys[0] else f'{v*100:.2f}%' if k==keys[2] else f'{v:.1f}' if k==keys[1] else f'{v:.2f}'
    R.table(['报告日期']+keys,[[d]+[show(k,D['idx'][d][k]) for k in keys] for d in ds[::-1]],[1.3]*5)
    for c in N.get('chapters',[]): R.h(c['title']); [R.para(x['text']) for x in c['paras']]
    if any(T.values()):
        R.h('每期专题摘要')
        for d in sorted(T,reverse=True):
            if T[d]: R.h(cn(d),3); [R.para(f'**{a}。** {b}') for a,b in T[d]]
    R.h('口径和局限'); [R.bul(x) for x in N.get('limits',[])]
    R.bul('板块股价用行业ETF代表。ETF对单只股票有权重上限，可能和板块指数差几个百分点。'); R.bul('不收录分析师的目标价和买卖评级。FactSet的数据和原文只供个人分析，不要转发或公开。')
    R.d.save(out); open(re.sub(r'\.docx$','',out)+'.txt','w',encoding='utf-8').write('\n'.join(R.log)+'\n'); print(out,'|',now,'|',len(R.log),'blocks')
if __name__=='__main__': build(*sys.argv[1:3]) if len(sys.argv)==3 else sys.exit(__doc__)
