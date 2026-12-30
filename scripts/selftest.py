"""Do the tools, the private data, the Sheet and the report still agree? Changes nothing.

  cd <work>/code; python3 selftest.py [--sheet <export of the Sheet .xlsx>] [--doc <read_doc result .json>] [--pdf <PDF of a stored issue> --date <its date>]

1. tools: Python packages, poppler and curl          2. quotes: check_quotes.py
3. reader (--pdf, --date): issue.py must read the same numbers from the PDF that are stored for that issue
4. Sheet (--sheet): every formula worked out again (check_sheet.py), cells typed by hand (typed.py), 原始数据 against raw_rows.json, and the report built from it against report.txt
5. live report (--sheet and --doc): no difference between the Google Doc and the report built from the Sheet
The last line is ALL OK only when everything was checked. NOTE lines are no errors, but somebody has to read them."""
import sys,os,json,subprocess,shutil,tempfile,atexit,importlib.util
from paths import WORK,load
H=os.path.dirname(os.path.abspath(__file__)); A=sys.argv[1:]; opt=lambda n:A[A.index(n)+1] if n in A else None; path=lambda n:opt(n) and os.path.abspath(opt(n)); pdf,sheet,doc,day=path('--pdf'),path('--sheet'),path('--doc'),opt('--date'); T=tempfile.mkdtemp(); atexit.register(shutil.rmtree,T,True); bad=[]; skip=[]
for x in(pdf,sheet,doc):
    if x and not os.path.isfile(x): sys.exit('no such file: '+x)
def say(ok,name,more=''): print('OK  ' if ok else 'FAIL',name,more); ok or bad.append(name)
def run(*c): p=subprocess.run([sys.executable,*c],capture_output=True,text=True,cwd=H); return p.returncode,(p.stdout+p.stderr).strip()
last=lambda t:t.splitlines()[-1][:300] if t else ''
def show(o,begin,n=20): x=[l for l in o.splitlines() if l.startswith(begin)]; [print('       ',l[:900]) for l in x[:n]]; len(x)>n and print('        …',len(x)-n,'more')
miss=[m for m in('docx','openpyxl','numpy','PIL') if not importlib.util.find_spec(m)]+[x for x in('pdfinfo','pdftotext','pdfimages','pdftoppm','curl') if not shutil.which(x)]
say(not miss,'tools','missing: '+', '.join(miss) if miss else '')
if miss: sys.exit('install them first: pip install python-docx openpyxl numpy pillow; apt-get install poppler-utils curl')
c,o=run('check_quotes.py'); say(c==0,'quotes',last(o)); c and show(o,('MISSING','no text')); raw=load('raw_rows.json',[])
if pdf and day:
    old={tuple(r[:5]):r[5] for r in raw if r[0]==day}; y=next((r for r in raw if r[0]==day and r[1]=='10年期美债收益率'),None); c,o=run('issue.py',pdf,day,T+'/iss',*(['--px',y[2],'--y10',str(round(y[5]*100,4))] if y else [])); got=json.load(open(T+'/iss/rows.json')) if c==0 else []
    wrong=[r[:6] for r in got if abs(old.get(tuple(r[:5]),1e9)-r[5])>1e-9]; say(bool(got) and bool(old) and not wrong,'reader',f'{len(got)} numbers read, {len(wrong)} different from raw_rows.json {wrong[:3] if wrong else ""}; {last(o)}')
else: skip.append('reader (needs --pdf and --date)')
if sheet:
    import openpyxl
    c,o=run('check_sheet.py',sheet); say(c==0,'Sheet',last(o)); show(o,('NOTE','DIFFERENT')); c,o=run('typed.py',sheet)
    if c==2: skip.append('typed cells (no typed.json yet, see typed.py)')
    else: say(c==0,'typed cells',last(o)); show(o,('NOTE','TYPED'),30)
    rows=[[str(r[0])[:10]]+list(r[1:]) for r in openpyxl.load_workbook(sheet,read_only=True,data_only=True)['原始数据'].iter_rows(min_row=2,max_col=8,values_only=True) if r[0]]
    eq=lambda a,b:a[:5]==b[:5] and a[6:]==b[6:] and isinstance(a[5],(int,float)) and abs(a[5]-b[5])<1e-9; k=next((i for i,(a,b) in enumerate(zip(rows,raw)) if not eq(a,b)),min(len(rows),len(raw)))
    say(k==len(rows)==len(raw),'raw rows',f'{len(rows)} in the Sheet, {len(raw)} in raw_rows.json'+('' if k==len(rows)==len(raw) else f'; first difference in row {k+2} of 原始数据'))
    if rows and raw and rows[-1][0]!=raw[-1][0]: print(f'        the Sheet ends with the issue of {rows[-1][0]}, the data folder with {raw[-1][0]}: the last update stopped halfway, or one side is old. Do not add an issue twice (references/weekly.md)')
    c,o=run('build_report.py',sheet,T+'/report.docx'); f=WORK+'/report.txt'
    if c: say(False,'report',last(o))
    elif not os.path.exists(f): skip.append('report text (no report.txt yet)')
    else: say(open(T+'/report.txt').read()==open(f).read(),'report','built from the Sheet against report.txt')
    if doc and not c: c,o=run('doc_diff.py',doc,T+'/report.docx',T+'/d.json'); d=[l for l in o.splitlines() if ' differences,' in l]; same=c==0 and bool(d) and d[-1].startswith('0 differences, 0 groups'); say(same,'live report',d[-1] if d else last(o)); same or show(o,('¶','table','NEW','DROP','   '))
if not(sheet and doc): skip.append('Sheet and live report (need --sheet and --doc)' if not sheet else 'live report (needs --doc)')
if skip: print('NOT CHECKED:',', '.join(skip))
print('FAILED: '+', '.join(bad) if bad else 'OK, but not everything was checked' if skip else 'ALL OK'); sys.exit(bool(bad))
