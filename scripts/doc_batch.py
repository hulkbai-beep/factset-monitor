"""Print one batch of the groups that doc_diff.py wrote, ready to be passed to update_doc.

  python3 doc_batch.py <diff.json> list [limit]        how the groups split into batches of about <limit> characters
  python3 doc_batch.py <diff.json> <n> [limit]         the requests of batch n as one JSON line (raw Chinese)

Send batch 1, 2, 3, ... in this order (last position first), each with writeControl.requiredRevisionId of a fresh read."""
import sys,json
def batches(path,limit=9000):
    G=json.load(open(path))['groups']; out=[]; n=0
    size=lambda g:sum(len(json.dumps(r,ensure_ascii=False,separators=(',',':'))) for r in g['req'])
    for g in G:
        k=size(g)
        if not out or n+k>limit and n: out.append([]); n=0
        out[-1].append(g); n+=k
    return out,size
if __name__=='__main__':
    path,what=sys.argv[1:3]; B,size=batches(path,int(sys.argv[3]) if len(sys.argv)>3 else 9000)
    if what=='list':
        for i,b in enumerate(B,1): print(i,len(b),'groups',sum(len(g['req']) for g in b),'requests',sum(map(size,b)),'characters |',b[0]['name'],'...',b[-1]['name'])
    else: print(json.dumps([r for g in B[int(what)-1] for r in g['req']],ensure_ascii=False,separators=(',',':')))
