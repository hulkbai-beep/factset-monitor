"""FactSet's own sector price changes, measured from the picture "Sector-Level Change in Fwd. 12-Month EPS vs. Price" (page "Forward 12M P/E Ratio: Sector Level").
The picture has no numbers, only dots, so the result is good to about half a point.
  python3 price_chart.py <issue.pdf> <folder for the picture>              saves the picture; read the outermost axis label (e.g. 20 for -20%..20%)
  python3 price_chart.py <issue.pdf> <folder for the picture> --range 20   prints price and forward EPS change of the 11 sectors and the index since the start of the quarter
A dot that is partly hidden by another one, or off the chart, is marked "hidden": do not use that number, take the text of the issue or look at the picture."""
import sys,os,subprocess,glob
import numpy as np
from PIL import Image
COL={'可选消费':(0,145,65),'必需消费':(158,0,0),'能源':(68,27,98),'金融':(0,174,239),'医疗保健':(255,255,0),'工业':(255,192,0),'信息技术':(191,191,191),'原材料':(191,144,0),'房地产':(255,128,128),'通信服务':(152,202,60),'公用事业':(56,89,136),'标普500':(24,42,84)}
def page(pdf):
    n=int([l for l in subprocess.run(['pdfinfo',pdf],capture_output=True,text=True).stdout.splitlines() if l.startswith('Pages')][0].split()[1])
    for p in range(15,n+1):
        t=subprocess.run(['pdftotext','-layout','-f',str(p),'-l',str(p),pdf,'-'],capture_output=True,text=True).stdout
        if 'Forward 12M P/E Ratio: Sector Level' in ' '.join(t.split())[:300]: return p
def grid(a):
    g=(np.abs(a-134).sum(2)<=6); c,r=g.sum(0),g.sum(1); H,W=g.shape
    v=[i for i in range(W) if c[i]>.5*c.max()]; h=[i for i in range(H) if r[i]>.5*r.max()]
    return (v,h) if c.max()>.3*H and r.max()>.4*W else None
def measure(png,R):
    a=np.asarray(Image.open(png).convert('RGB')).astype(int); v,h=grid(a); out={}
    mx,my=(v[0]+v[-1])/2,(h[0]+h[-1])/2; kx,ky=(v[-1]-v[0])/(2*R),(h[-1]-h[0])/(2*R)
    for s,c in COL.items():
        m=np.abs(a-np.array(c)).sum(2)<=12; m[h[-1]+5:]=False      # the legend is below the plot
        y,x=np.nonzero(m)
        if len(x)<30: out[s]=None; continue
        # the dot is where most pixels of this colour fall into one 38 x 38 square; anything else is stray
        I=np.pad(m.cumsum(0).cumsum(1),((1,0),(1,0))); n=I[38:,38:]-I[:-38,38:]-I[38:,:-38]+I[:-38,:-38]
        j,i=np.unravel_index(n.argmax(),n.shape); k=(x>=i)&(x<i+38)&(y>=j)&(y<j+38); x,y=x[k],y[k]
        w,t=x.max()-x.min()+1,y.max()-y.min()+1
        out[s]=(((x.max()+x.min())/2-mx)/kx,(my-(y.max()+y.min())/2)/ky,33<=w<=38 and 33<=t<=38)
    return out
if __name__=='__main__':
    pdf,d=sys.argv[1:3]; os.makedirs(d,exist_ok=True); p=page(pdf); assert p,'page not found'
    base=os.path.join(d,'chart'); [os.remove(f) for f in glob.glob(base+'-*.png')]
    subprocess.run(['pdfimages','-png','-f',str(p),'-l',str(p),pdf,base],check=True)
    pic=[f for f in sorted(glob.glob(base+'-*.png')) if min(Image.open(f).size)>200 and grid(np.asarray(Image.open(f).convert('RGB')).astype(int))]
    print('page',p,'picture',pic)
    if '--range' in sys.argv:
        R=float(sys.argv[sys.argv.index('--range')+1])
        for s,r in measure(pic[-1],R).items(): print(s,'not found' if r is None else f'price {r[0]:+.1f}  forward EPS {r[1]:+.1f}'+('' if r[2] else '  hidden'))
