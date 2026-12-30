"""Look for new issues of FactSet's Earnings Insight on FactSet's own site and download them, one PDF per issue.

  python3 fetch.py <folder> <from YYYY-MM-DD> [<to YYYY-MM-DD>]      every Thursday and Friday from the day after <from> to <to> (today)

Issues come out on Fridays, now and then on Thursdays. A corrected version has an A at the end of its name and is taken first. No file for a date (404) is normal: FactSet skips some weeks
and says so in the Author's Note on page 1 of the issue before. Give the date of the last stored issue as <from>. The PDFs are FactSet's: for your own reading, not to be passed on."""
import sys,os,datetime as dt,subprocess
URL='https://advantage.factset.com/hubfs/Website/Resources%20Section/Research%20Desk/Earnings%20Insight/EarningsInsight_{}.pdf'
def get(name,to):
    p=subprocess.run(['curl','-sS','-L','-m','120','-o',to,'-w','%{http_code}',URL.format(name)],capture_output=True,text=True); code=p.stdout.strip()
    ok=code=='200' and open(to,'rb').read(5)==b'%PDF-'
    if not ok and os.path.exists(to): os.remove(to)
    if not ok and code!='404': sys.exit(f'STOP: {name}: HTTP {code or "none"} {p.stderr.strip()[:200]}. This is not "no issue": the site could not be reached or refused. Allow advantage.factset.com in the network settings, or download the PDF by hand')
    return ok
if __name__=='__main__':
    if len(sys.argv)<3: sys.exit(__doc__)
    out=sys.argv[1]; a=dt.date.fromisoformat(sys.argv[2])+dt.timedelta(1); b=dt.date.fromisoformat(sys.argv[3]) if len(sys.argv)>3 else dt.date.today(); os.makedirs(out,exist_ok=True); n=0
    while a<=b:
        if a.weekday() in(3,4):
            for v in('A',''):
                name=a.strftime('%m%d%y')+v; to=os.path.join(out,f'{a}_EarningsInsight_{name}.pdf')
                if get(name,to): print('new issue',a,to); n+=1; break
            else: print('nothing on',a)
        a+=dt.timedelta(1)
    print(n,'issues found')
