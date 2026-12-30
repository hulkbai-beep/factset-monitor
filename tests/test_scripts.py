"""python3 -m unittest discover tests      Offline, with invented numbers (fake_rows.py). What only Google Sheets can calculate is not tested here: see references/setup.md."""
import sys,os,json,shutil,subprocess,tempfile,unittest,warnings
warnings.simplefilter('ignore',ResourceWarning)
ROOT=os.path.dirname(os.path.dirname(os.path.abspath(__file__))); sys.path[:0]=[os.path.join(ROOT,'tests')]
import fake_rows
class Work(unittest.TestCase):
    @classmethod
    def setUpClass(c):
        c.t=tempfile.mkdtemp(); c.home,c.w=c.t+'/home',c.t+'/w'; subprocess.run(['bash',ROOT+'/scripts/start.sh',c.home,c.w],check=True,capture_output=True)
        c.issues=fake_rows.issues(); c.put('raw_rows.json',[r for i in c.issues[:-1] for r in i]); c.days=[i[0][0] for i in c.issues]; c.put('files.json',{d:'ID'+d for d in c.days}); c.put('config.json',{'sheet_id':'SHEET','tabs':{'原始数据':11,'每周要点':12,'图表数据':13}})
    @classmethod
    def tearDownClass(c): shutil.rmtree(c.t)
    @classmethod
    def put(c,n,x): json.dump(x,open(f'{c.w}/{n}','w',encoding='utf-8'),ensure_ascii=False)
    def run_(s,*a,ok=True):
        p=subprocess.run([sys.executable,*a],cwd=s.w+'/code',capture_output=True,text=True); s.assertEqual(p.returncode==0,ok,p.stdout[-800:]+p.stderr[-1500:]); return p.stdout+p.stderr
    def new_issue(s):
        R=s.issues[-1]; os.makedirs(s.w+'/iss',exist_ok=True); own=('股价（行业ETF）',); px={r[3]:r[5] for r in R if r[1]==own[0] and r[4]=='收盘价'}; day=next(r[2] for r in R if r[1]=='收盘价')
        s.put('iss/rows.json',[r for r in R if r[1] not in own]); s.put('prices.json',{'date':day,**px})
        return s.run_('to_sheet.py','../iss','../prices.json')
    def test_new_issue(s):
        s.assertIn('rows.xlsx',s.new_issue()); n=len(json.load(open(s.w+'/raw_rows.json'))); s.put('week.json',{'quarter':'2030Q4','change':'a','topic':'b','caution':'c','pdf':'https://example.org'})
        q=json.loads(s.run_('to_sheet.py','--requests','../iss',str(n+1),'99','../week.json').splitlines()[-1]); s.assertEqual(q[0]['appendDimension']['sheetId'],11); s.assertEqual(q[3],{'deleteSheet':{'sheetId':99}})
        s.assertIn('STOP',s.run_('to_sheet.py','--requests','../iss',str(n),'99','../week.json',ok=False)); s.assertIn('STOP',s.run_('to_sheet.py','--requests','../iss',str(n+1),'11','../week.json',ok=False))
        shutil.copy(s.w+'/raw_rows.json',s.w+'/copy.json'); s.run_('to_sheet.py','--append','../iss','../copy.json'); s.assertIn('STOP',s.run_('to_sheet.py','--append','../iss','../copy.json',ok=False))
    def test_first_issue(s):
        s.new_issue(); s.put('none.json',[]); s.run_('to_sheet.py','--append','../iss','../none.json'); s.assertTrue(json.load(open(s.w+'/none.json')))
    def test_new_tracker(s):
        import openpyxl
        s.run_('new_tracker.py','../raw_rows.json','../t.xlsx'); wb=openpyxl.load_workbook(s.w+'/t.xlsx'); p=wb['参数和说明']; s.assertEqual([p[f'B{r}'].value for r in range(6,12)],['2030Q1','2030Q2','2030Q3','2030Q4','2030全年','2031全年']); s.assertEqual(wb['原始数据'].max_row,1+sum(map(len,s.issues[:-1])))
        s.assertEqual(wb['每周要点'].max_row,4+len(s.issues)-1); w=wb['每周要点']['D9'].value; s.assertIn('$A9',getattr(w,'text',w))
    def test_new_tracker_needs_four_quarters(s): s.put('few.json',[r for i in s.issues[:3] for r in i]); s.assertIn('four quarters',s.run_('new_tracker.py','../few.json','../f.xlsx',ok=False))
    def test_quotes(s):
        d=s.days[0]; open(f'{s.w}/clean/{d}.txt','w').write('Invented sentence: growth was 12.3% and 4 companies.'); s.put('topics.json',{d:[['题目','增长12.3%，有4家']]}); s.assertIn('missing 0',s.run_('check_quotes.py'))
        s.put('topics.json',{d:[['题目','增长12.4%']]}); s.assertIn('missing 1',s.run_('check_quotes.py',ok=False)); os.remove(s.w+'/topics.json')
    def test_reader_sentences(s):
        out=s.run_('-c',"import issue,re;t='Earnings Growth: For Q1 2031, the blended (year-over-year) earnings growth rate for the S&P 500 is 9.9%.';print(re.search(issue.P['growth'][0],t).groups(), issue.per('CY 2031'), issue.dictionary()['glyph'])"); s.assertIn("('Q1 2031', 'blended', '9.9')",out); s.assertIn('2031全年 {}',out)
    def test_growth_without_two_companies(s):
        s.assertIn("[('CY 2031', '9.9')]",s.run_('-c',"import issue,re;print(re.findall(issue.TWO,'NVIDIA and Micron. If these two companies were excluded, the estimated (year-over-year) earnings growth rate for the S&P 500 for CY 2031 would fall to 9.9% from 12.3%.'))"))
    def test_year_price(s):
        S=fake_rows.ALL; s.put('y.json',{'start':'2028-12-31','end':'2029-03-31','prices':{'2028-12-31':dict.fromkeys(S,100),'2029-03-31':dict.fromkeys(S,110)},'parts':[{'last':'2029-03-31','upto':'2029-03-31','change':dict.fromkeys(S,5)}]}); s.assertIn('能源: ETF +10.0%, FactSet +5.0%',s.run_('year_price.py','../y.json'))
    def test_new_year(s): q=json.loads(s.run_('new_year.py','2031','5','1','34').splitlines()[0]); s.assertEqual(q[0]['duplicateSheet']['newSheetName'],'2031全年')
    def test_template_holds_no_data(s):      # only formulas, texts and four settings: no numbers, no cached results, no cells that a formula once filled
        import openpyxl,re,zipfile
        t=ROOT+'/assets/tracker_template.xlsx'; wb=openpyxl.load_workbook(t); n={(w.title,c.coordinate):c.value for w in wb for r in w.iter_rows() for c in r if isinstance(c.value,(int,float))}
        s.assertEqual(n,{('2030全年','B7'):2030,('参数和说明','B5'):12,('参数和说明','B12'):.002,('参数和说明','B13'):.1}); s.assertEqual(wb['原始数据'].max_row,1)
        with zipfile.ZipFile(t) as z:
            for f in z.namelist():
                x=z.read(f).decode('utf-8','ignore'); s.assertNotRegex(x,r'</f><v>[^<]'); s.assertNotRegex(x,r'(docs|drive)\.google\.com/[^"<]{20}'); s.assertNotIn('Cache>',x)
        for w in wb:
            for r in w.iter_rows():
                for c in r:
                    a=getattr(c.value,'ref',None)
                    if a and ':' in a: s.assertFalse([d.coordinate for q in w[a] for d in q if d.value is not None and d.coordinate!=c.coordinate])
    def test_data_folder_in_a_repository(s):
        g=s.t+'/repo'; subprocess.run(['git','init','-q',g],check=True); p=subprocess.run(['bash',ROOT+'/scripts/start.sh',g+'/data',s.t+'/w2'],capture_output=True,text=True); s.assertEqual(p.returncode,1); s.assertIn('must not get into a repository',p.stdout)
if __name__=='__main__': unittest.main()
