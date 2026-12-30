"""Is every paragraph and table of the live Google Doc dressed like the others of its kind?

  python3 doc_style.py <read_doc result.json>

Works out the effective style (named style plus what is set on the paragraph or the text) and lists, for each kind of paragraph, the
different looks with their number. One look per kind is what we want; the rare looks are printed with the text they belong to."""
import sys,json,re,collections
d=json.load(open(sys.argv[1])); d=d.get('content',d); tab=d['tabs'][0]['documentTab']; body=tab['body']['content']
NS={s['namedStyleType']:s for s in tab['namedStyles']['styles']}
num=lambda v:(round(v.get('magnitude',0),1) if isinstance(v,dict) else v)
def col(c):
    c=(c or {}).get('color',{}).get('rgbColor') if c else None
    return None if c is None else '%02X%02X%02X'%tuple(round((c.get(k) or 0)*255) for k in('red','green','blue'))
def para(p):
    s={}
    for q in(NS['NORMAL_TEXT']['paragraphStyle'],NS[p['namedStyleType']]['paragraphStyle'],p): s.update({k:v for k,v in q.items() if v not in(None,)})
    return (p['namedStyleType'],s.get('alignment','START'),round(s.get('lineSpacing',100),1),num(s.get('spaceAbove',{})),num(s.get('spaceBelow',{})),num(s.get('indentStart',{})),num(s.get('indentFirstLine',{})),bool(s.get('keepWithNext')))
def text(t,n):
    s={}
    for q in(NS['NORMAL_TEXT']['textStyle'],NS[n]['textStyle'],t): s.update(q)
    return (num(s.get('fontSize',{})),bool(s.get('bold')),col(s.get('foregroundColor')),(s.get('weightedFontFamily') or {}).get('fontFamily'),'link' if s.get('link') else '',bool(s.get('italic')))
look=collections.defaultdict(lambda:collections.defaultdict(list)); prev=None; h3=False
for b in body:
    if 'paragraph' in b:
        p=b['paragraph']; t=''.join(e.get('textRun',{}).get('content','') for e in p['elements']).rstrip('\n'); n=p['paragraphStyle'].get('namedStyleType')
        if not n: continue
        pic=any('inlineObjectElement' in e for e in p['elements']); runs=[e['textRun'] for e in p['elements'] if e.get('textRun',{}).get('content','').strip('\n')]
        if n.startswith('HEADING'): h3=n=='HEADING_3'
        ex=[text(r.get('textStyle',{}),n) for r in runs]
        k=n if n!='NORMAL_TEXT' else 'picture' if pic else 'bullet' if 'bullet' in p else 'caption' if re.match(r'[表图]\d+(（续）)? ',t) and ex[0][1] else 'after a table' if not t and prev=='table' else 'empty' if not t else 'digest' if h3 else 'small print' if ex[0][0]<10 else 'text'
        look[k][para(p['paragraphStyle']),tuple(sorted({(e[0],e[2],e[3],e[4],e[5],e[1]) for e in ex},key=str)),(p.get('bullet') or {}).get('listId')].append(t[:24]); prev=k
    elif 'table' in b:
        t=b['table']; prev='table'; W=[num((c.get('width') or {})) for c in t['tableStyle']['tableColumnProperties']]; bad=[]
        first=t['tableRows'][0]['tableCells'][0]['content'][0]['paragraph']['elements'][0]['textRun']['content'].strip()
        al=[collections.Counter(para(r['tableCells'][c]['content'][0]['paragraph']['paragraphStyle'])[1] for r in t['tableRows']).most_common() for c in range(len(W))]
        sizes=collections.Counter(text(e['textRun'].get('textStyle',{}),'NORMAL_TEXT')[0] for r in t['tableRows'] for c in r['tableCells'] for q in c['content'] for e in q['paragraph']['elements'] if e['textRun']['content'].strip())
        sp=collections.Counter(para(q['paragraph']['paragraphStyle'])[2:5] for r in t['tableRows'] for c in r['tableCells'] for q in c['content'])
        va=collections.Counter(c['tableCellStyle'].get('contentAlignment') for r in t['tableRows'] for c in r['tableCells'])
        print(f"table [{first}] {len(t['tableRows'])}x{len(W)} at {b['startIndex']}: width {sum(W):.1f} {W}, alignment {[a if len(a)>1 else a[0][0] for a in al]}, sizes {dict(sizes)}, spacing {dict(sp)}, vertical {dict(va)}, header {t['tableRows'][0].get('tableRowStyle',{}).get('tableHeader')}, may break {sum(not r.get('tableRowStyle',{}).get('preventOverflow') for r in t['tableRows'])}")
print()
for k,v in look.items():
    print(k,sum(map(len,v.values())),'paragraphs,',len(v),'looks')
    for (p,t,l),x in sorted(v.items(),key=lambda z:-len(z[1])): print('   ',len(x),p,t,l,'' if len(x)>6 else x)
