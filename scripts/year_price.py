"""Price change of the sectors since the start of the year, from FactSet's own numbers instead of the sector ETFs (an ETF caps the weight of single stocks and can differ by many points).

  python3 year_price.py <year_price.json>
  {"start":"2030-12-31","end":"2031-06-12",
   "parts":[{"last":"2031-03-31","upto":"2031-04-02","change":{"标普500":1.0,"信息技术":2.0,...}}, {"last":"2031-06-12","upto":"2031-06-12","change":{...}}]}
One part for each quarter that has begun. change: percent from the start of that quarter to the day `upto`, from the text of the issue where it is given, else measured with price_chart.py.
`last` is the last day of the quarter (the end day for the running one): when FactSet's numbers run past it, the part is carried back with the ETF. Closing prices of all these days must be in
raw_rows.json (股价（行业ETF）) or in "prices" of the json: {"2031-04-02":{"标普500":..,"信息技术":..,...}}. Good to about one point: write whole numbers. For the index use its own change (ETF column)."""
import sys,json
from paths import load
S=['标普500','信息技术','通信服务','可选消费','必需消费','医疗保健','金融','工业','能源','原材料','房地产','公用事业']
def main(f):
    J=json.load(open(f,encoding='utf-8')); px={}
    for r in load('raw_rows.json',[]):
        if r[1]=='股价（行业ETF）': px.setdefault(r[2][:10],{})[r[3]]=r[5]
    for d,v in J.get('prices',{}).items(): px.setdefault(d,{}).update(v)
    P=J['parts']; a,b=J['start'],J['end']
    miss=[f'{d} {s}' for d in dict.fromkeys([a,b]+[p[k] for p in P for k in('last','upto')]) for s in S if s not in px.get(d,{})]
    if miss: sys.exit('closing prices missing: '+', '.join(miss[:20]))
    if P[-1]['last']!=b or [p['last'] for p in P]!=sorted(p['last'] for p in P): sys.exit('the parts must be in order, and the last one must end on "end"')
    out={}
    for s in S:
        m=1
        for p in P: m*=(1+p['change'][s]/100)*px[p['last']][s]/px[p['upto']][s]
        out[s]=((px[b][s]/px[a][s]-1)*100,(m-1)*100)
    for s,(e,x) in out.items(): print(f'{s}: ETF {e:+.1f}%, FactSet {x:+.1f}%; against the index {e-out[S[0]][0]:+.1f} and {x-out[S[0]][0]:+.1f} points')
    return out
if __name__=='__main__': main(sys.argv[1]) if len(sys.argv)==2 else sys.exit(__doc__)
