"""Second pass: open sites that gave no contact, no courses or almost no text in a real (hidden) Chrome, so pages built by JavaScript can be read.
Usage: python collect_browser.py DATADIR OUTDIR [--tabs 4] [--limit N] [--code C-56452]
Follows robots.txt. Does not retry sites that refused the script. Resumable. Create STOP in OUTDIR to stop."""
import sys,os,re,json,gzip,glob,time,socket,ipaddress,asyncio,argparse
from urllib.parse import urljoin,urlparse
from urllib.robotparser import RobotFileParser
import requests
from playwright.async_api import async_playwright
from collect_full import page,extract,KINDS,dom,UA,CO
KEEP=('code','name','state','dist','web','short','shared')
def load(d,pat='data*.jsonl'):
    o={}
    for f in sorted(glob.glob(os.path.join(d,pat))):
        for l in open(f,encoding='utf8'):
            try: x=json.loads(l); o[x['code']]=x
            except ValueError: pass
    return o
def public(h):
    try: return all(ipaddress.ip_address(a[4][0].split('%')[0]).is_global for a in socket.getaddrinfo(h,None))
    except Exception: return False
def robots(u):
    rp=RobotFileParser()
    try: q=requests.get(urljoin(u,'/robots.txt'),headers={'User-Agent':UA},timeout=8); rp.parse(q.text.splitlines() if q.status_code==200 and '<html' not in q.text.lower() else [])
    except Exception: rp.parse([])
    return rp
async def visit(br,url):
    P=[]; rp=await asyncio.to_thread(robots,url)
    if not rp.can_fetch(UA,url) or not await asyncio.to_thread(public,urlparse(url).hostname): return P
    cx=await br.new_context(user_agent=UA,accept_downloads=False,service_workers='block'); ok={}
    async def rt(r):
        q=r.request; h=urlparse(q.url).hostname
        if q.resource_type in('image','media','font') or not h: return await r.abort()
        if h not in ok: ok[h]=await asyncio.to_thread(public,h)
        await (r.continue_() if ok[h] else r.abort())
    try:
        await cx.route('**/*',rt); pg=await cx.new_page(); pg.on('dialog',lambda d: asyncio.ensure_future(d.dismiss()))
        async def grab(u,kind):
            r=await pg.goto(u,wait_until='domcontentloaded',timeout=20000)
            if r and r.status>=400: return None
            try: await pg.wait_for_load_state('networkidle',timeout=5000)
            except Exception: pass
            old=-1
            for _ in range(16): # wait until the page stops growing and no longer says it is loading
                await pg.wait_for_timeout(600)
                n,busy=await pg.evaluate("()=>{const t=document.body?document.body.innerText:'';return [t.length,/\\bloading\\b|please wait/i.test(t)]}")
                if n==old and not busy: break
                old=n
            p,lk=page((await pg.content()).encode('utf8','ignore'),pg.url,kind); P.append(p); return lk
        lk=await grab(url,'home')
        if lk is None: return P
        root=pg.url; seen={root.rstrip('/')}; todo=[]
        for kind,n,rx in KINDS:
            c=[]
            for a,t in lk:
                try: u=urljoin(root,a); u=u if '#/' in u else u.split('#')[0]; q=urlparse(u)
                except ValueError: continue
                if q.scheme not in('http','https') or dom(u)!=dom(root) or re.search(r'\.(pdf|jpe?g|png|webp|docx?|xlsx?|zip|mp4)$',q.path.lower()): continue
                k=(t+' | '+q.path+q.fragment).lower()
                if re.search(rx,k) and not re.search(r'former|alumni|login|news|event|gallery|calendar',k) and u.rstrip('/') not in seen: seen.add(u.rstrip('/')); c.append((not re.search(rx,t.lower()),len(t),u))
            todo+=[(kind,u) for *_,u in sorted(c)[:n]]
        for kind,u in todo:
            if not rp.can_fetch(UA,u): continue
            await asyncio.sleep(1)
            try: await grab(u,kind)
            except Exception: pass
    except Exception: pass
    finally: await cx.close()
    return P
async def main():
    a=argparse.ArgumentParser(); a.add_argument('data'); a.add_argument('out'); a.add_argument('--tabs',type=int,default=4); a.add_argument('--limit',type=int,default=0); a.add_argument('--code',default=''); a=a.parse_args()
    if os.name=='nt':
        import ctypes; k=ctypes.windll.kernel32; k.GetCurrentProcess.restype=ctypes.c_void_p; k.SetPriorityClass(ctypes.c_void_p(k.GetCurrentProcess()),0x4000)
    os.makedirs(a.out,exist_ok=True); done=set(load(a.out,'data_browser.jsonl')); G={}
    for d in load(a.data,'data[0-9]*.jsonl').values():
        if d['code'] not in done and not d['err'] and not d.get('spam') and (not(d['emails'] or d['phones']) or not d.get('courses') or d['chars']<1500): G.setdefault(d['web'],[]).append(d)
    J=sorted(G.items(),key=lambda x:(a.code not in [d['code'] for d in x[1]] if a.code else 0,not any(d['short'] for d in x[1]),any(d['emails'] or d['phones'] for d in x[1]),x[1][0]['code'][::-1]))
    if a.limit: J=J[:a.limit]
    print(len(J),'sites to open',flush=True); T=time.time(); c=hit=0; it=iter(J)
    async with async_playwright() as pw:
        br=await pw.chromium.launch(channel='chrome',headless=True)
        with open(os.path.join(a.out,'data_browser.jsonl'),'a',encoding='utf8') as f, open(os.path.join(a.out,'pages_browser.jsonl.gz'),'ab') as z:
            async def work():
                nonlocal c,hit
                for web,ds in it:
                    if os.path.exists(os.path.join(a.out,'STOP')): return
                    try: P=await asyncio.wait_for(visit(br,web),150)
                    except Exception: P=[]
                    z.write(gzip.compress((json.dumps(dict(web=web,pages=P,err=''),ensure_ascii=False)+'\n').encode('utf8','ignore'))); z.flush()
                    for d in ds:
                        n=extract({**{k:d[k] for k in KEEP},'err':'','pages':list(P)}) if P else d
                        n['browser']=True; f.write(json.dumps(n,ensure_ascii=False)+'\n'); c+=1; hit+=bool(n['emails'] or n['phones'])
                    f.flush()
                    if c%50<len(ds): print(time.strftime('%H:%M'),c,'done',hit,'now have a contact',flush=True)
            await asyncio.gather(*[work() for _ in range(a.tabs)])
        await br.close()
    print(f'finished {c}, {hit} now have a contact, {time.time()-T:.0f}s',flush=True)
if __name__=='__main__': asyncio.run(main())
