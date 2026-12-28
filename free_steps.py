"""Free steps after the main run: find working websites for colleges whose address is dead or missing, visit them, and give missed ones a second try in hidden Chrome.
Everything goes to the 'free' folder, which update_input.py, combine.py and build_aicte.py also read. Safe to run again after an interruption.
Usage: python free_steps.py            python free_steps.py --test N OUTFILE  (only look for websites, N of each kind)"""
import sys,os,re,json,time,glob,random,subprocess,collections as C,openpyxl,xlsxwriter
from concurrent.futures import ThreadPoolExecutor,as_completed
sys.dont_write_bytecode=True; HERE=os.path.dirname(os.path.abspath(__file__)); os.chdir(HERE); sys.path[:0]=[HERE,'D:/AICTE colleges']
import find_websites as F
from match_aicte import W,GEN
log=lambda *a: print(time.strftime('%d %b %H:%M'),*a,flush=True); ENDS=('.ac.in','.edu.in','.org','.in','.com','.org.in','.co.in')
def rows(pat):
    for f in sorted(glob.glob(pat)):
        for l in open(f,'rb'):
            try: yield json.loads(l)
            except ValueError: pass
def split(name):
    """AISHE names often carry a code in front and an address behind: return (name, rest)."""
    n=re.sub(r'^\s*(?:[A-Z]{0,2}\d+[A-Z]?\s*[-:. ]\s*)','',str(name)); p=[x.strip() for x in re.split(r',|\bDist(?:rict|t)?\b\.?|\bTal(?:uka|uk)?\b\.?|\bPost\b',n,flags=re.I) if x.strip()] or [n]; k=1
    while k<len(p) and not [w for w in W(' '.join(p[:k])) if w not in GEN]: k+=1
    return ' '.join(p[:k]),' '.join(p[k:])
def stems(web):
    h=re.sub(r'^\w+:/*','',str(web).strip().lower()).split('/')[0].split(':')[0].split('@')[-1]; h=re.sub(r'^www\d?\.|^www(?=[a-z]{4})|^ww\.|^wwww\.','',h); m=re.match(r'([a-z0-9-]{4,})\.[a-z.]+$',h)
    return (h,m[1]) if m else (h,'')
def look(j):
    code,name,state,dist,web=j; a,b=split(name); r=[code,'','',a,b+' '+dist,dist]; seen=[]; h,s=stems(web) if web else ('','')
    if s: seen=[x for x in F.DNS.map(F.dns,dict.fromkeys([h,h.replace('.or.in','.org.in')]+[s+e for e in ENDS])) if x][:6]
    for x in seen: # same address with another ending: name words and place must be on the page
        v=F.check(r,x)
        if v and v[0]: return dict(code=code,name=name,state=state,dist=dist,web='http://'+x+'/',how='same address, corrected',title=re.sub(r'\s+',' ',v[3]).strip())
    for x in [x for x in F.DNS.map(F.dns,[c+t for c in F.cands(r) for t in ENDS[:5]]) if x and x not in seen][:6]: # address made from the name: the full name must stand on the page
        v=F.check(r,x)
        if v and v[0] and v[1]: return dict(code=code,name=name,state=state,dist=dist,web='http://'+x+'/',how='found by name',title=re.sub(r'\s+',' ',v[3]).strip())
    return dict(code=code,web='')
def jobs():
    E={}; ok=set()
    for d in rows('full/data*.jsonl'):
        if d['err']: E[d['code']]=d['err']
        else: ok.add(d['code'])
    dead=[];none=[]
    for r in openpyxl.load_workbook('backup/original.xlsx',read_only=True)['All colleges'].iter_rows(min_row=2,max_col=5,values_only=True):
        if not r[4]: none.append((*r[:4],''))
        elif r[0] not in ok and E.get(r[0])=='domain not found': dead.append(tuple(r[:5]))
    return dead,none
def find(X,fn,threads=20):
    n=f=0; last=time.time()
    with ThreadPoolExecutor(threads) as ex, open(fn,'a',encoding='utf8') as o:
        for x in as_completed([ex.submit(look,j) for j in X]):
            n+=1
            if x.exception(): continue
            d=x.result(); f+=bool(d['web']); o.write(json.dumps(d,ensure_ascii=False)+'\n'); o.flush()
            if time.time()-last>300: last=time.time(); log(f'{n}/{len(X)} tried, {f} websites found')
    return n,f
def run(*a): return subprocess.run([sys.executable,'-W','ignore','-u',*a],capture_output=True,text=True,encoding='utf8',errors='ignore')
def text(p):
    try: return open(p,encoding='utf8',errors='ignore').read()
    except OSError: return ''
if __name__=='__main__':
    if os.name=='nt':
        import ctypes; k=ctypes.windll.kernel32; k.GetCurrentProcess.restype=ctypes.c_void_p; k.SetPriorityClass(ctypes.c_void_p(k.GetCurrentProcess()),0x4000)
    if sys.argv[1:2]==['--test']:
        a,b=jobs(); random.seed(5); N=int(sys.argv[2]); print('dead',len(a),'no website',len(b),flush=True); print(find(random.sample(a,N)+random.sample(b,N),sys.argv[3],25)); os._exit(0)
    log('waiting for the main run, its retry stage and the AICTE websites')
    while not('opened this time' in text('full/workflow_log.txt') and 'websites visited:' in text('D:/AICTE colleges/step4_log.txt')): time.sleep(60)
    a,b=jobs(); done={d['code'] for d in rows('free/found.jsonl')}; X=[x for x in a+b if x[0] not in done]; log(len(a),'dead addresses,',len(b),'without a website,',len(X),'to look for'); log('search finished: %d tried, %d found'%find(X,'free/found.jsonl'))
    wb=xlsxwriter.Workbook('free/sites.xlsx'); s=wb.add_worksheet('All colleges'); wb.add_worksheet('Shortlist').write_row(0,0,['code']); s.write_row(0,0,['code','name','state','district','website'])
    for i,d in enumerate({d['code']:d for d in rows('free/found.jsonl') if d['web']}.values(),1):
        for k,v in enumerate((d['code'],d['name'],d['state'],d['dist'],d['web'])): s.write_string(i,k,str(v or ''))
    wb.close(); r=run('collect_full.py','free/sites.xlsx','free','--threads','20'); log('websites visited:',(r.stdout.strip().split('\n') or [''])[-1],r.stderr[-300:])
    for i in range(40):
        r=run('collect_browser.py','free','free','--tabs','2','--limit','100'); L=[l for l in r.stdout.strip().split('\n') if l]; log('second try in Chrome:',L[-1] if L else '',r.stderr[-200:] if r.returncode else '')
        if r.returncode or L and L[0].startswith('0 sites'): break
    if re.search(r'ALL STAGES COMPLETE|STOPPED EARLY',text('full/workflow_log.txt').strip().split('\n')[-1]): r=run('update_input.py','India colleges state-wise.xlsx','full'); log('India Excel:',r.stdout.strip()[-150:])
    r=run('combine.py'); log('combined Excel:',(r.stdout+r.stderr).strip()[-200:]); log('FREE STEPS COMPLETE'); os._exit(0)
