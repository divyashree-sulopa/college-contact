"""Runs every stage in order and passes missed colleges to the next one. Safe to run again after any interruption.
  Stage 1  collect_full.py     normal read of every website
  Stage 2  retry               sites that timed out, dropped the connection or could not be looked up
  Stage 3  collect_browser.py  sites that opened but showed no contact, or were nearly blank, in a hidden Chrome
  The data goes into the input workbook itself: after every 1,000 colleges (or 35 minutes) and at the end.
Usage: python workflow.py COLLEGE_LIST OUTDIR WORKBOOK_TO_UPDATE [--browser-limit N]     Create STOP in OUTDIR to stop."""
import sys,os,re,json,gzip,glob,time,subprocess,threading
from concurrent.futures import ThreadPoolExecutor,as_completed
from collect_full import group,dom
from collect_browser import load
book,od,out=sys.argv[1:4]; lim=int(sys.argv[5]) if '--browser-limit' in sys.argv else 0
J=lambda *p: os.path.join(od,*p); stop=lambda: os.path.exists(J('STOP')); log=lambda *a: print(time.strftime('%d %b %H:%M'),*a,flush=True)
LOW=0x4000 if os.name=='nt' else 0; lock=threading.Lock()
def excel(tell=[0]):
    with lock:
        r=subprocess.run([sys.executable,'update_input.py',out,od],capture_output=True,text=True,creationflags=LOW); m=(r.stdout.strip() or r.stderr.strip()[-200:])
        if r.returncode!=3 or time.time()-tell[0]>900: log('Excel:',m); tell[0]=time.time() if r.returncode==3 else 0
        return r.returncode==0
def count(): return sum(sum(1 for _ in open(f,'rb')) for f in glob.glob(J('data*.jsonl')))
def refresher():
    n0=-1000; t0=0
    while True:
        n=count()
        if (n-n0>=1000 or n>n0 and time.time()-t0>2100) and excel(): n0=n; t0=time.time()
        time.sleep(60)
def shard_done(k):
    try: t=open(J(f'log{k}.txt'),encoding='utf8',errors='ignore').read().strip().split('\n')[-1]
    except OSError: return False
    m=re.match(r'finished (\d+)/(\d+)',t); return bool(m and m[1]==m[2])
def stage1():
    P={}
    while not all(shard_done(k) for k in(0,1)):
        for k in(0,1):
            f=J(f'data{k}.jsonl'); alive=(k in P and P[k].poll() is None) or (k not in P and os.path.exists(f) and time.time()-os.path.getmtime(f)<600)
            if not alive and not shard_done(k) and not stop():
                log(f'stage 1: starting or resuming part {k}'); P[k]=subprocess.Popen([sys.executable,'-W','ignore','-u','collect_full.py',book,od,'--shard',f'{k}/2','--threads','20'],stdout=open(J(f'log{k}.txt'),'a',encoding='utf8'),stderr=subprocess.STDOUT)
        if stop(): return False
        time.sleep(30)
    return True
TEMP=re.compile(r'domain not found|Timeout|Connection|Chunked|HTTP 5\d\d|HTTP 408|TooManyRedirects|extract')
def stage2():
    f=J('data2_retry.jsonl'); done=set(load(od,'data2_retry.jsonl')); G={}
    for d in load(od,'data[01].jsonl').values():
        if d['err'] and TEMP.search(d['err']) and d['code'] not in done: G.setdefault(dom(d['web']),[]).append({k:d[k] for k in('code','name','state','dist','web','short','shared')})
    n=sum(map(len,G.values())); ok=c=0; log(f'stage 2: retrying {n} colleges')
    with ThreadPoolExecutor(16) as ex, open(f,'a',encoding='utf8') as o, gzip.open(J('pages2_retry.jsonl.gz'),'at',encoding='utf8') as z:
        run=lambda v: None if stop() else group(v)
        for x in as_completed([ex.submit(run,v) for v in G.values()]):
            r=x.result()
            if not r: continue
            for p in r[1]: z.write(json.dumps(p,ensure_ascii=False).encode('utf8','ignore').decode('utf8')+'\n')
            for d in r[0]: o.write(json.dumps(d,ensure_ascii=False)+'\n'); c+=1; ok+=not d['err']
            o.flush()
    log(f'stage 2: {ok} of {c} opened this time'); return not stop()
def stage3():
    bad=0
    while not stop():
        r=subprocess.run([sys.executable,'-W','ignore','-u','collect_browser.py',od,od,'--tabs','4','--limit',str(lim or 300)],capture_output=True,text=True,encoding='utf8',errors='ignore')
        L=[l for l in r.stdout.strip().split('\n') if l]
        if L and L[0].startswith('0 sites'): break
        if r.returncode: bad+=1; log('stage 3 problem, retrying:',r.stderr.strip()[-200:]); time.sleep(20)
        else: bad=0; log('stage 3:',L[-1] if L else '')
        if bad>=5: log('stage 3 stopped after repeated problems'); return False
        if lim: break
    return not stop()
def polish():
    log('re-reading the saved pages with the latest rules'); r=subprocess.run([sys.executable,'reextract.py',od],capture_output=True,text=True,creationflags=LOW)
    log('done' if not r.returncode else 'skipped: '+r.stderr.strip()[-200:])
if __name__=='__main__':
    os.makedirs(od,exist_ok=True); threading.Thread(target=refresher,daemon=True).start(); log('workflow started, stage 1: normal read')
    ok=stage1()
    if ok: log('stage 1 complete'); time.sleep(5); ok=stage2()
    if ok: polish()
    if ok: log('stage 3: opening missed sites in Chrome'); ok=stage3()
    if ok: polish()
    while not excel(): time.sleep(60)
    log('ALL STAGES COMPLETE' if ok else 'STOPPED EARLY, run again to continue')
