"""Collect published contact details from college websites (resumable).
Usage: python collect_contacts.py WORKBOOK OUT.jsonl [--shard 0/2] [--threads 20] [--limit N]
Shortlisted colleges go first. Run the same command again to resume. Create a file named STOP beside OUT to stop.
Reads public pages only: follows robots.txt, at most 5 pages per site, 1 second apart, one visitor per domain."""
import sys,os,re,json,time,socket,ipaddress,zlib,argparse,threading,collections as C
from urllib.parse import urljoin,urlparse,unquote
from urllib.robotparser import RobotFileParser
from concurrent.futures import ThreadPoolExecutor,wait,FIRST_COMPLETED
import requests,openpyxl
from requests.adapters import HTTPAdapter
from bs4 import BeautifulSoup
UA='Mozilla/5.0 (compatible; CollegeContactReader/1.0)'
EM=re.compile(r'[A-Za-z0-9][\w.+-]*@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}')
def base(h):
    p=re.sub('^www\.','',h.lower().split(':')[0]).split('.')
    return '.'.join(p[-3:] if len(p)>2 and p[-2] in('ac','edu','co','org','net','gov','res') else p[-2:])
def deob(t): return re.sub(r'\s*[\[({]\s*dot\s*[\])}]\s*','.',re.sub(r'\s*[\[({]\s*(?:at|@)\s*[\])}]\s*','@',t,flags=re.I),flags=re.I)
def esc(e,on):
    l=e.split('@')[0].lower()
    if re.search(r'webmaster|noreply|no-reply|example|yourname|grievance|ragging|icc|scst|library|alumni|hostel|hod|exam|coe|career|\bhr\b|recruit',l): return 9
    if 'vice' in l: return 8
    if 'principal' in l: return 0 if on else 1
    if re.search(r'^(info|office|contact|mail|enquiry|admin|college|director|registrar|reach)',l): return 2 if on else 5
    if re.search(r'admission|placement|tpo',l): return 4 if on else 8
    return 7
PH=re.compile(r'(?<![\d/.-])(?:\+?91[\s\-–.]*)?(?:\(?0?\d{2,5}\)?[\s\-–.]*)?\d{3,5}[\s\-–.]?\d{3,5}(?![\d/])')
def ph(x):
    n=re.sub(r'\D','',x)
    if len(n)>=12 and n.startswith('91'): n=n[2:]
    n=n.lstrip('0')
    if n.startswith('1800') and len(n) in(10,11): return n
    return n if len(n)==10 and n[0]!='1' and len(set(n))>3 else ''
def fmt(n): return n if n.startswith('1800') else ('+91 '+n[:5]+' '+n[5:] if n[0] in '6789' else '0'+n)
NM=re.compile(r'^(?:\W*)((?:Prof|Dr|Mr|Mrs|Ms|Er|Rev|Fr|Sr|Thiru|Smt)\b\.?[\s.]*(?:\(?(?:Dr|Prof|Mrs|Mr|Ms|Er|Fr|Sr)\b\)?[\s.]*)*[A-Z][A-Za-z.\' ]{3,40})')
PL=re.compile(r'^\W*(?:the\s+)?principal(?:\s*(?:&|and|/|,|cum)\s*(?:director|professor|secretary))?\W*$',re.I)
def nice(m):
    x=re.split(r'\b(?:Principal|Director|Professor|Ph|M\.?\s?Tech|M\.?E|B\.?E|MBA|Phone|Email|Mobile|is|has|was)\b',m)[0]; x=re.sub(r'\s+',' ',x).strip(' .,'); 
    b=re.sub(r'\b(?:Prof|Dr|Mr|Mrs|Ms|Er|Rev|Fr|Sr|Thiru|Smt)\b\.?','',x).strip(' .')
    return x if len(re.sub('[^A-Za-z]','',b))>=4 and not re.search(r'college|institut|engineer|depart|desk|message|kalam|ambedkar',x,re.I) else ''

import certifi
from urllib3.util.ssl_ import create_urllib3_context
class Blocked(Exception): pass
class Safe(HTTPAdapter):
    """Refuse private or local network addresses, including after redirects."""
    # The certificate list is loaded once and shared; loading it per site cost about a second of processor time each. Certificates and host names are still fully checked.
    ctx=create_urllib3_context(); ctx.load_verify_locations(certifi.where())
    def init_poolmanager(self,*a,**k): super().init_poolmanager(*a,ssl_context=self.ctx,**k)
    def cert_verify(self,conn,url,verify,cert):
        if verify is not True and verify!=certifi.where(): return super().cert_verify(conn,url,verify,cert)
        conn.cert_reqs='CERT_REQUIRED'; conn.ca_certs=conn.ca_cert_dir=None
    def send(self,req,**k):
        for a in socket.getaddrinfo(urlparse(req.url).hostname,None):
            if not ipaddress.ip_address(a[4][0].split('%')[0]).is_global: raise Blocked('private address')
        return super().send(req,**k)
def dom(u): return re.sub(r'^www\.','',re.sub(r'^https?://','',u).split('/')[0].split(':')[0]).lower()
def get(s,u,cap=1500000):
    r=s.get(u,timeout=(6,10),stream=True); t=time.time(); b=b''
    for c in r.iter_content(4096): # small pieces, so a site that drips data cannot hold a visitor for ever
        b+=c
        if len(b)>cap or time.time()-t>12: break
    r.close(); return r,b
def page(b,url):
    so=BeautifulSoup(b,'lxml'); lk=[(a.get('href','').strip(),a.get_text(' ',strip=True)[:120]) for a in so.find_all('a',href=True)]
    title=so.title.get_text(' ',strip=True) if so.title else ''
    for x in so(['script','style','noscript']): x.extract()
    return dict(url=url,title=title,text=so.get_text('\n',strip=True)[:60000],links=[l for l in lk if l[0].lower().startswith(('mailto:','tel:'))]),lk
def fetch(web):
    d=dict(pages=[],err=''); h=urlparse(web).netloc.split(':')[0]; bare=re.sub(r'^www\.','',h); res=None
    s=requests.Session(); s.headers['User-Agent']=UA; s.max_redirects=6; s.mount('http://',Safe()); s.mount('https://',Safe())
    try:
        for u in dict.fromkeys([web,f'https://{h}/',f'https://www.{bare}/' if h==bare else f'https://{bare}/']):
            try:
                rp=RobotFileParser(); q,qb=get(s,urljoin(u,'/robots.txt'),200000); qt=qb.decode('utf8','ignore')
                rp.parse(qt.splitlines() if q.status_code==200 and '<html' not in qt.lower() else [])
                if not rp.can_fetch(UA,u): d['err']='robots.txt disallows'; return d
                x,b=get(s,u)
                if x.status_code==200: res=(x,b); break
                d['err']=f'HTTP {x.status_code}'
                if x.status_code in(401,403,429): break
            except socket.gaierror: d['err']='domain not found'
            except requests.exceptions.SSLError: d['err']='certificate error'
            except Exception as e: d['err']=type(e).__name__
        if not res: return d
        d['err']=''; x,b=res; p,lk=page(b,x.url); d['pages'].append(p)
        host=dom(x.url); sc={}
        for a,txt in lk:
            try: u=urljoin(x.url,a).split('#')[0]; pu=urlparse(u)
            except ValueError: continue
            k=(txt+' '+pu.path).lower()
            if pu.scheme not in('http','https') or dom(u)!=host or re.search(r'\.(pdf|jpe?g|png|docx?|xlsx?|zip|mp4)$',pu.path.lower()) or u==x.url: continue
            v=5 if re.search(r'contact|reach us',k) else 4 if re.search(r'principal',k) and not re.search('vice|former|list',k) else 0
            if v: sc[u]=max(v,sc.get(u,0))
        for u in [u for u in sc if sc[u]==5][:2]+[u for u in sc if sc[u]==4][:2]:
            try:
                if not rp.can_fetch(UA,u): continue
                time.sleep(1); y,b=get(s,u)
                if y.status_code==200 and 'html' in y.headers.get('content-type','html'): d['pages'].append(page(b,y.url)[0])
            except Exception: pass
        return d
    finally: s.close()
SPAM=re.compile(r'domain (?:is |name is )?for sale|buy this domain|casino|slot gacor|togel|sportsbook|escort',re.I)
STOPW={'college','institute','institution','engineering','technology','management','sciences','science','studies','arts','commerce','education','school','degree','mahavidyalaya','mahavidhyalaya','women','girls','nursing','pharmacy','teacher','training'}
def extract(d):
    h=base(urlparse(d['pages'][0]['url']).netloc) if d['pages'] else ''; E={};P=C.Counter();PS={};N=C.Counter();NS={}
    for p in d['pages']:
        con=bool(re.search('contact|reach',p['url'],re.I)); t=deob(p['text'])
        em=EM.findall(t)+[e for l,_ in p['links'] if l.lower().startswith('mailto:') for e in EM.findall(unquote(l[7:].split('?')[0]))]
        for e in em:
            e=e.lower().strip('.-'); on=base(e.split('@')[1])==h
            if re.search(r'\.(png|jpe?g|gif|webp|svg)$',e): continue
            if re.search(r'@(your|my|example|sample|test|dummy|demo|domain|email|company|website|college|sitename|mysite)[a-z-]*\.(com|org|in|net)$|^(your|test|demo|user|name|abc|xyz)[a-z]*@|sentry|wixpress',e) and not on: continue
            s=esc(e,on)
            if s<7 and e not in E: E[e]=(s,p['url'],on)
        for l,_ in p['links']:
            if l.lower().startswith('tel:') and ph(l[4:]): n=ph(l[4:]); P[n]+=3+2*con; PS.setdefault(n,p['url'])
        L=[x.strip() for x in t.split('\n') if x.strip()]
        for i,x in enumerate(L):
            c=' '.join(L[max(0,i-1):i+1])
            if re.search(r'phone|\bph\b|tel|mobile|call|contact|office|☎|📞|landline|\+91',c,re.I) and not re.search(r'fax|ragging|helpline|whatsapp|warden|hostel|police',c,re.I):
                for m in PH.findall(x):
                    n=ph(m)
                    if n: P[n]+=1+2*con; PS.setdefault(n,p['url'])
            if PL.match(x):
                for j,w in((i-1,3),(i+1,2)):
                    if 0<=j<len(L):
                        m=NM.match(L[j]); y=nice(m[1]) if m else ''
                        if y: N[y]+=w; NS.setdefault(y,p['url'])
            m=re.match(r'^(.{6,60}?)[,\s–-]+Principal\W*$',x)
            if m and NM.match(m[1]) and not re.search('vice',x,re.I):
                y=nice(NM.match(m[1])[1])
                if y: N[y]+=3; NS.setdefault(y,p['url'])
    e=sorted(E.items(),key=lambda k:k[1][0]); d['email']=e[0][0] if e else ''; d['esrc']=e[0][1][1] if e else ''; d['eon']=e[0][1][2] if e else None
    q=[n for n,_ in P.most_common(2)]; d['phone']=' / '.join(map(fmt,q)); d['psrc']=PS[q[0]] if q else ''
    b=N.most_common(2); d['prin']=b[0][0] if b and (len(b)==1 or b[0][1]>b[1][1]) else ''; d['nsrc']=NS.get(d['prin'],''); d['alt']=[x for x,_ in N.most_common(4)]

    n=0
    if d['pages']:
        t=d['pages'][0]['title']+' '+d['pages'][0]['text']; tl=' '.join(p['title']+' '+p['text'] for p in d['pages']).lower()
        d['spam']=bool(SPAM.search(t[:4000]))
        w=set(re.findall('[a-z]{5,}',d['name'].lower()))-STOPW; d['name_on_site']=(any(x in tl for x in w) if w else None)
        n=sum(len(p['text']) for p in d['pages'])
    d['chars']=n; d['npages']=len(d['pages']); del d['pages']; return d
def group(rs):
    cache={}; out=[]
    for r in rs:
        if r['web'] not in cache:
            if cache: time.sleep(1)
            cache[r['web']]=fetch(r['web'])
        f=cache[r['web']]
        try: out.append(extract(dict(r,pages=list(f['pages']),err=f['err'])))
        except Exception as e: out.append(dict(r,err='extract '+type(e).__name__))
    return out
def main():
    a=argparse.ArgumentParser(); a.add_argument('book'); a.add_argument('out'); a.add_argument('--shard',default='0/1'); a.add_argument('--threads',type=int,default=20); a.add_argument('--limit',type=int,default=0); a=a.parse_args()
    k,m=map(int,a.shard.split('/')); done=set()
    if os.path.exists(a.out):
        for l in open(a.out,encoding='utf8'):
            try: done.add(json.loads(l)['code'])
            except ValueError: pass
    wb=openpyxl.load_workbook(a.book,read_only=True,data_only=True)
    done|={r[0] for r in wb['Autonomous contacts'].iter_rows(min_row=2,values_only=True)}
    short={r[0] for r in wb['Shortlist'].iter_rows(min_row=2,values_only=True)}
    G=C.defaultdict(list); shared=C.Counter()
    for r in wb['All colleges'].iter_rows(min_row=2,values_only=True):
        if not r[4]: continue
        g=dom(r[4]); shared[g]+=1
        if r[0] not in done and zlib.crc32(g.encode())%m==k: G[g].append(dict(code=r[0],name=r[1],state=r[2],dist=r[3],web=r[4],short=r[0] in short))
    wb.close()
    for g in G:
        for r in G[g]: r['shared']=shared[g]
    jobs=sorted(G.values(),key=lambda v:(not any(r['short'] for r in v),zlib.crc32(v[0]['code'].encode())))
    if a.limit: jobs=jobs[:a.limit]
    N=sum(map(len,jobs)); T=time.time(); c=0; hit=0; stop=os.path.join(os.path.dirname(os.path.abspath(a.out)),'STOP')
    print(f'shard {a.shard}: {N} colleges on {len(jobs)} sites to do, {len(done)} already done',flush=True)
    it=iter(jobs); run=set(); last=0
    with ThreadPoolExecutor(a.threads) as ex, open(a.out,'a',encoding='utf8') as f:
        while True:
            while len(run)<a.threads*2 and not os.path.exists(stop):
                j=next(it,None)
                if j is None: break
                run.add(ex.submit(group,j))
            if not run: break
            ok,run=wait(run,return_when=FIRST_COMPLETED)
            for x in ok:
                for d in x.result(): f.write(json.dumps(d,ensure_ascii=False)+'\n'); c+=1; hit+=bool(d.get('email') or d.get('phone'))
            f.flush()
            if time.time()-last>60: last=time.time(); print(f'{time.strftime("%H:%M")} {c}/{N} done, {hit} with contact, {c/(time.time()-T)*60:.0f}/min',flush=True)
    print(f'finished {c}/{N}, {hit} with contact, {time.time()-T:.0f}s',flush=True)
if __name__=='__main__': main()
