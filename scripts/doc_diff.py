"""What to change in the live Google Doc so that it says the same as a freshly built report.docx.

  python3 doc_diff.py <read_doc result.json> <report.docx> [out.json] [say|quiet]

Prints the differences for reading and writes the groups of update_doc requests to out.json, last position first. Positions in a group
are only valid when every group with a higher position has been sent before it, so: send the groups in the order of the file, in one or
more batches, each with writeControl.requiredRevisionId from a fresh read. doc_batch.py prints a batch for sending.
Handles changed text, new and dropped paragraphs, new and dropped rows and columns, and whole tables that are new or gone. A table can gain
rows and lose columns at once, but not gain and lose rows (then every row is written again in place). Pictures are never touched: Docs
cannot take a picture from a file."""
import sys,json,re,difflib,itertools
from docx import Document
from docx.oxml.ns import qn
OBJ='\ufffc'; STY={'Title':'TITLE','Heading 1':'HEADING_1','Heading 2':'HEADING_2','Heading 3':'HEADING_3'}
u16=lambda s:len(s.encode('utf-16-le'))//2
hexof=lambda c:'%02X%02X%02X'%tuple(round((c.get(k) or 0)*255) for k in('red','green','blue'))
def rgb(h): return {'color':{'rgbColor':dict(zip(('red','green','blue'),(round(int(h[i:i+2],16)/255,3) for i in(0,2,4))))}}

# ---------- the live Doc
def gpara(p,start,end):
    runs=[]; pos=start
    for e in p['elements']:
        if 'textRun' in e:
            t=e['textRun']['content']; ts=e['textRun'].get('textStyle',{}); fg=ts.get('foregroundColor',{}).get('color',{}).get('rgbColor'); r=dict(t=t,b=bool(ts.get('bold')),link=(ts.get('link') or {}).get('url'),at=e.get('startIndex',pos),style=ts,color=hexof(fg) if fg else None)
            if t=='\v' and runs: r.update(b=runs[-1]['b'],link=runs[-1]['link'])      # Docs does not make a line break bold
            runs.append(r)
        else: runs.append(dict(t=OBJ if 'inlineObjectElement' in e else '',b=False,link=None,at=e.get('startIndex',pos),style={}))
        pos=e['endIndex']
    if runs and runs[-1]['t'].endswith('\n'): runs[-1]['t']=runs[-1]['t'][:-1]
    return dict(k='p',start=start,end=end,sty=p['paragraphStyle'].get('namedStyleType'),bul='bullet' in p,runs=[r for r in runs if r['t']],pstyle=p['paragraphStyle'],text=''.join(r['t'] for r in runs))
def gdoc(path):
    d=json.load(open(path)); d=d.get('content',d); out=[]
    for b in d['tabs'][0]['documentTab']['body']['content']:
        if 'paragraph' in b: out.append(gpara(b['paragraph'],b.get('startIndex',0),b['endIndex']))
        elif 'table' in b:
            rows=[]
            for r in b['table']['tableRows']:
                rows.append([dict(p=[gpara(x['paragraph'],x['startIndex'],x['endIndex']) for x in c['content']],bg=(lambda q:hexof(q) if q else None)(c['tableCellStyle'].get('backgroundColor',{}).get('color',{}).get('rgbColor'))) for c in r['tableCells']])
            pads={json.dumps({k:v.get('magnitude',0) for k,v in c['tableCellStyle'].items() if k.startswith('padding')},sort_keys=True) for r in b['table']['tableRows'] for c in r['tableCells']}
            out.append(dict(k='t',start=b['startIndex'],end=b['endIndex'],rows=rows,pads=[json.loads(z) for z in pads],text='\n'.join('|'.join('/'.join(q['text'] for q in c['p']) for c in r) for r in rows)))
    return d['revisionId'],out
# ---------- the new docx
def dpara(p,part,base=False):
    runs=[]
    for r in p.iter(qn('w:r')):
        t=''.join('\v' if x.tag==qn('w:br') else OBJ if x.tag==qn('w:drawing') else (x.text or '') for x in r if x.tag in(qn('w:t'),qn('w:br'),qn('w:drawing')))
        if not t: continue
        h=r.getparent(); link=part.rels[h.get(qn('r:id'))].target_ref if h.tag==qn('w:hyperlink') else None
        rp=r.find(qn('w:rPr')); b=rp.find(qn('w:b')) if rp is not None else None; c=rp.find(qn('w:color')) if rp is not None else None
        runs.append(dict(t=t,b=b is not None and b.get(qn('w:val')) not in('0','false'),link=link,color=c.get(qn('w:val')) if c is not None else None))
        if t=='\v' and len(runs)>1: runs[-1].update(b=runs[-2]['b'],link=runs[-2]['link'])
    s=p.find(qn('w:pPr')); s=s.find(qn('w:pStyle')) if s is not None else None
    return dict(k='p',runs=runs,sid=s.get(qn('w:val')) if s is not None else 'Normal',text=''.join(r['t'] for r in runs))
def docx(path):
    D=Document(path); names={s.style_id:s.name for s in D.styles}; out=[]
    for el in D.element.body:
        if el.tag==qn('w:p'):
            p=dpara(el,D.part); n=names.get(p['sid'],'Normal'); p.update(sty=STY.get(n,'NORMAL_TEXT'),bul=n=='List Bullet',cap=n=='Caption'); out.append(p)
            if p['cap']: p['runs']=[dict(r,b=True) for r in p['runs']]        # bold comes from the style there
        elif el.tag==qn('w:tbl'):
            rows=[]
            for r in el.iter(qn('w:tr')):
                row=[]
                for c in r.iter(qn('w:tc')):
                    s=c.find(qn('w:tcPr')).find(qn('w:shd')); row.append(dict(p=[dpara(x,D.part) for x in c.iter(qn('w:p'))],bg=s.get(qn('w:fill')).upper() if s is not None else None))
                rows.append(row)
            w=[int(g.get(qn('w:w'))) for g in el.find(qn('w:tblGrid'))]; out.append(dict(k='t',rows=rows,width=[round(468*z/sum(w)*20)/20 for z in w],text='\n'.join('|'.join('/'.join(q['text'] for q in c['p']) for c in r) for r in rows)))
    return out
# ---------- match the blocks of the two versions
def ratio(x,y): return difflib.SequenceMatcher(None,x,y,autojunk=False).ratio()
def pair_tables(ta,tb):                           # which new table is which old one: same order, best likeness of the header and the first column
    key=lambda t:' '.join(c['p'][0]['text'] for c in t['rows'][0])+' '+' '.join(r[0]['p'][0]['text'] for r in t['rows'])
    if len(ta)==len(tb): return dict(zip(range(len(ta)),range(len(tb))))
    like={(i,j):ratio(key(x),key(y))+(len(x['rows'][0])==len(y['rows'][0]))*.5 for i,x in enumerate(ta) for j,y in enumerate(tb)}
    if len(ta)<len(tb): return dict(enumerate(max(itertools.combinations(range(len(tb)),len(ta)),key=lambda q:sum(like[i,j] for i,j in enumerate(q)))))
    return {i:j for j,i in enumerate(max(itertools.combinations(range(len(ta)),len(tb)),key=lambda q:sum(like[i,j] for j,i in enumerate(q))))}
is_cap=lambda x:bool(re.match(r'[表图]\d+(（续）)? ',x['text'])) and x['runs'][0]['b']
def align(a,b,band=170):
    ta=[i for i,x in enumerate(a) if x['k']=='t']; tb=[j for j,y in enumerate(b) if y['k']=='t']; tp={ta[i]:tb[j] for i,j in pair_tables([a[i] for i in ta],[b[j] for j in tb]).items()}; memo={}
    def cost(i,j):
        x,y=a[i],b[j]
        if x['k']!=y['k']: return 9
        if x['k']=='t': return 0 if tp.get(i)==j else 9
        if (x['sty'],x['bul'])!=(y['sty'],y['bul']) or (OBJ in x['text'])!=(OBJ in y['text']): return 9
        if x['text']==y['text']: return 0
        if x['sty']=='HEADING_3' or not x['text'] or not y['text']: return 9
        if bool(x['runs'][0]['b'])!=bool(y['runs'][0]['b']) or is_cap(x)!=bool(y.get('cap')): return 9
        if (i,j) not in memo: r=ratio(x['text'],y['text']); memo[i,j]=1.6*(1-r) if r>.25 else 1.62
        return memo[i,j]
    n,m=len(a),len(b); INF=1e9; f=[[INF]*(m+1) for _ in range(n+1)]; f[0][0]=0; w={}
    for i in range(n+1):
        for j in range(m+1):
            if abs(i-j)>band: continue
            if i and f[i-1][j]+.8<f[i][j]: f[i][j]=f[i-1][j]+.8; w[i,j]=(-1,0)
            if j and f[i][j-1]+.8<f[i][j]: f[i][j]=f[i][j-1]+.8; w[i,j]=(0,-1)
            if i and j and f[i-1][j-1]<f[i][j]:
                c=f[i-1][j-1]+cost(i-1,j-1)
                if c<=f[i][j]: f[i][j]=c; w[i,j]=(-1,-1)
    i,j=n,m; out=[]
    while i or j:
        di,dj=w[i,j]; out.append((i-1 if di else None,j-1 if dj else None)); i+=di; j+=dj
    return out[::-1]
# ---------- requests
def ins(i,t): return {'insertText':{'location':{'index':i},'text':t}}
def dele(i,j): return {'deleteContentRange':{'range':{'startIndex':i,'endIndex':j}}}
def tsty(i,j,st,f): return {'updateTextStyle':{'range':{'startIndex':i,'endIndex':j},'textStyle':st,'fields':f}}
def psty(i,j,st,f): return {'updateParagraphStyle':{'range':{'startIndex':i,'endIndex':j},'paragraphStyle':st,'fields':f}}
def pt(x): return {'magnitude':x,'unit':'PT'}
GAP=45                                            # equal text shorter than this between two changes is written again: cheaper than one more request
def segments(old,new):                            # [(from, to, new text)] in old, last first
    ops=[list(o[1:]) for o in difflib.SequenceMatcher(None,old,new,autojunk=False).get_opcodes() if o[0]!='equal']; out=[]
    for i1,i2,j1,j2 in ops:
        if out and i1-out[-1][1]<GAP: out[-1][1],out[-1][3]=i2,j2
        else: out.append([i1,i2,j1,j2])
    return [(i1,i2,new[j1:j2]) for i1,i2,j1,j2 in out][::-1]
def swap(at,old,new):                             # keeps the style of the run it is in
    q=[]
    for i1,i2,t in segments(old,new):
        i,j=at+u16(old[:i1]),at+u16(old[:i2])
        if not t: q.append(dele(i,j))
        elif i1 or not old: q+= [ins(i,t)]+([dele(i+u16(t),j+u16(t))] if j>i else [])
        elif j>i:                                 # at the start of a run: write after its first character, then remove the old text around it
            c=u16(old[0]); q+=[ins(i+c,t)]+([dele(i+c+u16(t),j+u16(t))] if j-i>c else [])+[dele(i,i+c)]
        else: c=u16(old[0]); q+=[ins(i+c,t+old[0]),dele(i,i+c)]
    return q
def merge(rs):
    out=[]
    for r in rs:
        if out and (out[-1]['b'],out[-1]['link'])==(r['b'],r['link']): out[-1]=dict(out[-1],t=out[-1]['t']+r['t'])
        else: out.append(dict(r))
    return out
def marks(pos,runs,base=0):                       # bold and links of a text whose plain style is already right
    q=[]
    for r in merge(runs):
        n=u16(r['t'])
        if r['b']: q.append(tsty(pos,pos+n,{'bold':True},'bold'))
        if r['link']: q.append(tsty(pos,pos+n,{'link':{'url':r['link']}},'link'))
        pos+=n
    return q
def edit(x,y):
    if x['text']==y['text'] and [(r['b'],r['link'],r['t']) for r in merge(x['runs'])]==[(r['b'],r['link'],r['t']) for r in merge(y['runs'])]: return []
    a,b=merge(x['runs']),merge(y['runs'])
    if [(r['b'],r['link']) for r in a]==[(r['b'],r['link']) for r in b]: return [r for u,v in reversed(list(zip(a,b))) for r in swap(u['at'],u['t'],v['t'])]
    if not a: return [ins(x['start'],y['text'])]+marks(x['start'],y['runs'])
    s=x['start']; t=y['text']; L=u16(x['text']); c=u16(x['text'][0])
    return [ins(s+c,t)]+([dele(s+c+u16(t),s+u16(t)+L)] if L>c else [])+[dele(s,s+c),tsty(s,s+u16(t),{'bold':False},'bold')]+marks(s,y['runs'])
# ---------- new paragraphs, written behind the paragraph in front of them (they take over its look)
KEEP=('alignment','lineSpacing','spaceAbove','spaceBelow','indentFirstLine','indentStart','keepWithNext')
kind=lambda y:'T' if y['k']=='t' else y['sty'][-1] if y['sty'].startswith('HEADING') else 'bul' if y['bul'] else 'cap' if y.get('cap') else 'sp' if not y['text'] else 'note' if any(r.get('color')=='5B6472' for r in y['runs']) else 'dig' if y['runs'][0]['b'] and y.get('dig') else 'p'
def group(prev,ys):
    at=prev['end']-1; q=[]; seq=[]; tables=[]; pos=at; txt=''; pk='head' if prev['k']=='p' and (prev['sty'].startswith('HEADING') or not prev['text']) else 'bul' if prev['bul'] else 'dig' if prev['runs'] and prev['runs'][0]['b'] else 'p'
    # behind the 5-point empty line under a table the look is reset too, like behind a heading
    for k,y in enumerate(ys):
        if y['k']=='t':
            if not seq: sys.exit(f"STOP: the table that begins with {y['rows'][0][0]['p'][0]['text']!r} is missing in the live Doc, but the paragraph in front of it is still there: {prev['text'][:40]!r}. Delete this caption and the empty line behind it in the Doc (deleteContentRange), read the Doc again and run doc_diff.py again: it then writes the caption and the table together.")
            tables.append((seq[-1],y)); continue
        if kind(y)=='sp': assert ys[k-1]['k']=='t'; continue
        txt+='\n'+y['text']; seq.append((pos+1,pos+1+u16(y['text']),y)); pos+=1+u16(y['text'])
    q.append(ins(at,txt)); runs=[]
    for s,e,y in seq:
        k=kind(y)
        if runs and runs[-1][2]==k: runs[-1][1]=e
        else: runs.append([s,e,k])
    if pk=='bul':                                 # everything that is not a bullet
        nb=[]
        for s,e,k in runs:
            if k=='bul': continue
            if nb and nb[-1][1]+1==s: nb[-1][1]=e
            else: nb.append([s,e])
        q+=[{'deleteParagraphBullets':{'range':{'startIndex':s,'endIndex':e}}} for s,e in nb]
        for s,e in nb: q+=[psty(s,e+1,{'namedStyleType':'NORMAL_TEXT'},'*'),tsty(s,e+1,{},'*')]
    if pk=='head': assert not any(k=='bul' for _,_,k in runs); q+=[psty(seq[0][0],seq[-1][1]+1,{'namedStyleType':'NORMAL_TEXT'},'*'),tsty(seq[0][0],seq[-1][1]+1,{},'*')]
    for s,e,k in runs:
        if k in '123': q.append(psty(s,e,{'namedStyleType':'HEADING_'+k},'namedStyleType'+(',spaceBelow' if pk=='dig' else '')))
        elif k=='cap': q+=[psty(s,e,{'lineSpacing':77.92,'spaceAbove':pt(6),'spaceBelow':pt(4),'keepWithNext':True},'lineSpacing,spaceAbove,spaceBelow,keepWithNext'),tsty(s,e+1,{'bold':True,'fontSize':pt(9.5)},'bold,fontSize')]
        elif k=='note': q.append(tsty(s,e,{'fontSize':pt(9),'foregroundColor':rgb('5B6472')},'fontSize,foregroundColor'))
        else: assert k==pk or pk=='bul' and k in('p',) or pk=='head' and k in('p','dig') or (pk,k) in(('dig','p'),('p','dig')),(pk,k)
    for s,e,y in seq: q+=[] if kind(y)=='cap' else marks(s,y['runs'])
    for (s,e,cap),t in reversed(tables): q+=new_table(e,t)
    return q
GREEN,YELLOW=('DDF3E0','0B6B1A'),('FFF1D0','7A5200')
def look(c):                                      # (fill, bold, colour) a cell should have
    r=c['p'][0]['runs']; return c['bg'] if c['bg']!='FFFFFF' else None,any(z['b'] for z in r),next((z['color'] for z in r if z.get('color')),None)
def boxes(cells):                                 # {(r,c)} -> rectangles (r,c,rows,cols)
    out=[]; left=set(cells)
    for r,c in sorted(cells):
        if (r,c) not in left: continue
        w=1
        while (r,c+w) in left: w+=1
        h=1
        while all((r+h,c+k) in left for k in range(w)): h+=1
        w1=1; h1=1
        while (r+h1,c) in left: h1+=1
        if h1>w*h: w,h=w1,h1
        for i in range(h):
            for k in range(w): left.discard((r+i,c+k))
        out.append((r,c,h,w))
    return out
def fill(T,r,c,h,w,color): return {'updateTableCellStyle':{'tableRange':{'tableCellLocation':{'tableStartLocation':{'index':T},'rowIndex':r,'columnIndex':c},'rowSpan':h,'columnSpan':w},'tableCellStyle':{'backgroundColor':rgb(color)} if color else {},'fields':'backgroundColor'}}
class Grid:                                       # where the text of each cell starts
    def __init__(s,T,size): s.T=T; s.size=size    # size[r][c] = length of the content with its line end
    def at(s,r,c): return s.T+1+sum(1+sum(1+n for n in q) for q in s.size[:r])+1+sum(1+n for n in s.size[r][:c])+1
def paint(g,cells,now):                           # fills, bold and colour of the given cells {(r,c):(fill,bold,colour)}; now = what they have already
    q=[]
    for f in sorted({v[0] for k,v in cells.items() if v[0]!=now.get(k,(None,))[0]},key=str): q+=[fill(g.T,*b,f) for b in boxes({k for k,v in cells.items() if v[0]==f and now.get(k,(None,))[0]!=f})]
    todo={k:v[1:] for k,v in cells.items() if v[1:]!=now.get(k,(None,False,None))[1:] and g.size[k[0]][k[1]]>1}
    while todo:
        (r,c),v=min(todo.items()); w=1
        while todo.get((r,c+w))==v: w+=1
        for k in range(w): del todo[r,c+k]
        had=[now.get((r,c+k),(None,False,None)) for k in range(w)]; f=[]; st={}
        if any(h[1]!=v[0] for h in had): f.append('bold'); st['bold']=v[0]
        if any(h[2]!=v[1] for h in had): f.append('foregroundColor'); st.update({'foregroundColor':rgb(v[1])} if v[1] else {})
        q.append(tsty(g.at(r,c),g.at(r,c+w-1)+g.size[r][c+w-1]-1,st,','.join(f)))
    return q
# line spacing: the docx has .73 in its cells; Docs shows 100 for the converted ones but draws 73%, so a table made here needs 73
PAD={'paddingTop':1,'paddingBottom':1,'paddingLeft':3.5,'paddingRight':3.5}      # like the tables converted from the docx, which show no padding at all; a table made with insertTable starts with 5 on every side
def padding(T): return {'updateTableCellStyle':{'tableStartLocation':{'index':T},'tableCellStyle':{k:pt(v) for k,v in PAD.items()},'fields':','.join(PAD)}}
def new_table(i,t):                               # i = the line end of the caption
    R,C=len(t['rows']),len(t['rows'][0]); T=i+1; g=Grid(T,[[1]*C for _ in range(R)]); q=[{'insertTable':{'rows':R,'columns':C,'location':{'index':i}}}]; e=i+3+R*(2*C+1)
    q+=[psty(e,e+1,{'namedStyleType':'NORMAL_TEXT','lineSpacing':100,'spaceBelow':pt(0)},'*'),tsty(e,e+1,{'fontSize':pt(5)},'*')]
    a0,a1=g.at(0,0),g.at(R-1,C-1)+1; q+=[psty(a0,a1,{'alignment':'END','lineSpacing':73,'spaceBelow':pt(0),'keepWithNext':True},'alignment,lineSpacing,spaceAbove,spaceBelow,keepWithNext'),tsty(a0,a1,{'fontSize':pt(9)},'*')]   # '*' is refused for paragraphs in a table; a range that starts at the table start would also change the caption
    for r in range(R): q.append(psty(g.at(r,0),g.at(r,0)+1,{'alignment':'START'},'alignment'))
    for r in reversed(range(R)):
        for c in reversed(range(C)):
            x=t['rows'][r][c]['p'][0]['text']
            if x: q.append(ins(g.at(r,c),x)); 
    g.size=[[u16(c['p'][0]['text'])+1 for c in r] for r in t['rows']]
    b=lambda w:{'color':rgb('D5DAE1'),'width':pt(w),'dashStyle':'SOLID'}
    cs=lambda f:{'updateTableCellStyle':{'tableStartLocation':{'index':T},'tableCellStyle':f,'fields':','.join(f)}}
    q.append(cs({'contentAlignment':'MIDDLE','borderTop':b(.5),'borderBottom':b(.5),'borderLeft':b(0),'borderRight':b(0)})); q.append(padding(T))
    q+=paint(g,{(r,c):look(t['rows'][r][c]) for r in range(R) for c in range(C)},{})
    q+=widths(T,t['width'],None)
    q+=[{'updateTableRowStyle':{'tableStartLocation':{'index':T},'tableRowStyle':{'preventOverflow':True},'fields':'preventOverflow'}},{'pinTableHeaderRows':{'tableStartLocation':{'index':T},'pinnedHeaderRowsCount':1}}]
    return q
def widths(T,new,old):
    q=[]
    for w in sorted(set(new),key=new.index):
        cols=[k for k,v in enumerate(new) if v==w and not (old and k<len(old) and old[k] is not None and abs(old[k]-w)<.3)]
        if cols: q.append({'updateTableColumnProperties':{'tableStartLocation':{'index':T},'columnIndices':cols,'tableColumnProperties':{'widthType':'FIXED_WIDTH','width':pt(w)},'fields':'widthType,width'}})
    return q
def lines_new(kx,ky):                             # which of ky are new, the rest matching kx in order
    n=len(ky)-len(kx); assert n>=0
    return min(itertools.combinations(range(1,len(ky)),n),key=lambda q:sum(1-ratio(u,v) for u,v in zip(kx,(z for k,z in enumerate(ky) if k not in q))))
def table(x,y,say):
    T=x['start']; X,Y=x['rows'],y['rows']; name=Y[0][0]['p'][0]['text']+' '+Y[0][1]['p'][0]['text'].replace('\v',' ')
    sig=lambda t,c:' '.join(r[c]['p'][0]['text'] for r in t); q=[]; cols=rows=nocols=norows=()
    cx,cy=[[sig(t,c) for c in range(len(t[0]))] for t in(X,Y)]; rx,ry=[['|'.join(c['p'][0]['text'] for c in r) for r in t] for t in(X,Y)]
    if len(cx)<len(cy): cols=lines_new(cx,cy)
    if len(cx)>len(cy): nocols=lines_new(cy,cx)
    if len(rx)<len(ry): rows=lines_new(rx,ry)
    if len(rx)>len(ry): norows=lines_new(ry,rx)
    size=[[sum(p['end']-p['start'] for p in c['p']) for c in r] for r in X]; now={(r,c):look(X[r][c]) for r in range(len(X)) for c in range(len(X[0]))}; old=[[c['p'][0] for c in r] for r in X]
    loc=lambda r,c:{'tableStartLocation':{'index':T},'rowIndex':r,'columnIndex':c}
    for r in reversed(norows): q.append({'deleteTableRow':{'tableCellLocation':loc(r,0)}}); del size[r],old[r]; now={(a-(a>r),b):v for (a,b),v in now.items() if a!=r}
    for c in reversed(nocols):
        q.append({'deleteTableColumn':{'tableCellLocation':loc(0,c)}}); now={(a,b-(b>c)):v for (a,b),v in now.items() if b!=c}
        for z in size+old: del z[c]
    for r in rows:                                # written in front of the row that follows, or behind the last one
        below=r>=len(size); ref=r-1 if below else r; q.append({'insertTableRow':{'tableCellLocation':loc(ref,0),'insertBelow':below}}); size.insert(r,[1]*len(size[0])); old.insert(r,[None]*len(size[0]))
        had={b:now[ref,b] for b in range(len(size[0]))}; now={((a+1 if a>=r else a),b):v for (a,b),v in now.items()}; now.update({(r,b):v for b,v in had.items()})
    for c in cols:
        right=c>=len(size[0]); ref=c-1 if right else c; q.append({'insertTableColumn':{'tableCellLocation':loc(0,ref),'insertRight':right}}); had={a:now[a,ref] for a in range(len(size))}; now={(a,(b+1 if b>=c else b)):v for (a,b),v in now.items()}; now.update({(a,c):v for a,v in had.items()})
        for r in range(len(size)): size[r].insert(c,1); old[r].insert(c,None)
    g=Grid(T,size)
    if rows or cols: say.append(f'table "{name}": new rows {list(rows)}, new columns {list(cols)}')
    if norows or nocols: say.append(f'table "{name}": dropped rows {[X[r][0]["p"][0]["text"] for r in norows]}, dropped columns {[X[0][c]["p"][0]["text"] for c in nocols]}')
    for r in reversed(range(len(Y))):
        for c in reversed(range(len(Y[0]))):
            py=Y[r][c]['p'][0]; px=old[r][c]
            if px is None:
                if py['text']: q.append(ins(g.at(r,c),py['text']))
            else:
                d=g.at(r,c)-px['start']; e=edit(dict(px,start=px['start']+d,runs=[dict(z,at=z['at']+d) for z in px['runs']]),py)
                if e: say.append(f'table "{name}" [{Y[r][0]["p"][0]["text"]} / {Y[0][c]["p"][0]["text"]}]\n   - {px["text"]}\n   + {py["text"]}'); q+=e
    g.size=[[u16(c['p'][0]['text'])+1 if c['p'][0]['text'] or len(c['p'])==1 else 1 for c in r] for r in Y]
    want={(r,c):look(Y[r][c]) for r in range(len(Y)) for c in range(len(Y[0]))}; q+=paint(g,want,now)
    other=[f'{Y[r][0]["p"][0]["text"]} / {Y[0][c]["p"][0]["text"]}'.replace('\v',' ') for (r,c),v in sorted(want.items()) if v!=now.get((r,c),(None,False,None)) and old[r][c] is not None and old[r][c]['text']==Y[r][c]['p'][0]['text']]
    if other: say.append(f'table "{name}": same text, other fill, bold or colour in {len(other)} cells: '+', '.join(other[:12]))
    if cols or nocols: q+=widths(T,y['width'],None)
    if any(z and z!=PAD for z in x['pads']): q.append(padding(T)); say.append(f'table "{name}": cell padding {x["pads"]}')
    return q
def main(jf,df,out=None,how='say'):
    rev,a=gdoc(jf); b=docx(df)
    if a and a[0]['k']=='p' and not a[0]['text'] and b[0]['text']: a=a[1:]
    h=''
    for y in b:
        if y['k']=='p' and y['sty'].startswith('HEADING'): h=y['sty'] if y['sty']=='HEADING_3' else ''
        elif y['k']=='p': y['dig']=h=='HEADING_3'
    G=[]; say=[]; pairs=align(a,b); last=None; run=[]
    def flush(nxt=None):
        nonlocal run
        if run and nxt and run[0]['k']=='p' and run[0]['bul'] and nxt['k']=='p' and nxt['bul'] and not (last['k']=='p' and last['bul']):   # first bullets of a list: in front of the old first one
            assert all(y['bul'] for y in run); pos=nxt['start']; txt=''.join(y['text']+'\n' for y in run); q=[ins(pos,txt),tsty(pos,pos+u16(txt),{},'*')]
            for y in run: q+=marks(pos,y['runs']); pos+=u16(y['text'])+1
            G.append((nxt['start']-.5,'new in front of '+repr(nxt['text'][:16]),q)); say.append(f'NEW in front of {nxt["text"][:20]!r}\n   + '+'\n   + '.join(y['text'] for y in run)); run=[]
        if run: G.append((last['end']-.5,'new behind '+repr(last['text'][:16]),group(last,run))); say.append(f'NEW behind {last["text"][:20]!r}: {len(run)} blocks\n   + '+'\n   + '.join(y['text'][:120].replace('\n',' / ') for y in run)); run=[]
    for i,j in pairs:
        if i is None: run.append(b[j]); continue
        flush(a[i]); x=a[i]; last=last if j is None and x['k']=='t' else x        # nothing can be written behind a table that goes
        if j is None: say.append(f'DROP\n   - {x["text"][:200]}'); G.append((x['start'],'drop',[dele(x['start'],x['end'])])); continue
        y=b[j]
        if x['k']=='p':
            q=edit(x,y)
            if q: G.append((x['start'],y['text'][:16],q)); say.append(f'¶{i} {x["sty"]}'+(' (same text, only bold or links differ)' if x['text']==y['text'] else '')+f'\n   - {x["text"]}\n   + {y["text"]}')
        else:
            q=table(x,y,say)
            if q: G.append((x['start'],'table '+y['rows'][0][0]['p'][0]['text'],q))
    flush(); G.sort(key=lambda g:-g[0])
    if how=='say': print('\n'.join(say))
    print(len(say),'differences,',len(G),'groups,',sum(len(g[2]) for g in G),'requests,',sum(len(json.dumps(r,ensure_ascii=False,separators=(',',':'))) for g in G for r in g[2]),'characters'); print('requiredRevisionId',rev)
    if out: json.dump(dict(rev=rev,groups=[dict(pos=p,name=n,req=q) for p,n,q in G]),open(out,'w'),ensure_ascii=False,separators=(',',':'))
    return G
if __name__=='__main__': main(*sys.argv[1:5])
