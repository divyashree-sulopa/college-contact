"""Collect ALL published emails, phones (labelled by role), courses and address from college websites. Resumable.
Usage: python collect_full.py WORKBOOK OUTDIR [--shard 0/2] [--threads 20] [--sample N]
Public pages only: follows robots.txt, at most 11 pages per site, 1 second apart, one visitor per domain.
Create a file named STOP in OUTDIR to stop. Page text is kept in pages*.jsonl.gz so results can be re-made without revisiting."""
import sys,os,re,json,time,gzip,zlib,socket,argparse,collections as C
from urllib.parse import urljoin,urlparse,unquote
from urllib.robotparser import RobotFileParser
from concurrent.futures import ThreadPoolExecutor,wait,FIRST_COMPLETED
import requests,openpyxl
from bs4 import BeautifulSoup
from collect_contacts import UA,Safe,dom,get,deob,base,NM,PL,nice,EM,SPAM,STOPW
KINDS=[('contact',2,r'contact|reach[ -]?us'),('placement',2,r'placement|\btpo\b|training (?:and|&) placement'),('admission',2,r'admission|enquir'),
 ('courses',3,r'course|program(?:me)?s?\b|academics?\b|departments?\b|branches|intake'),('principal',1,r'principal')]
def page(b,url,kind):
    so=BeautifulSoup(b,'lxml'); title=so.title.get_text(' ',strip=True) if so.title else ''; lk=[]
    for x in so(['script','style','noscript']): x.extract()
    for a in so.find_all('a',href=True):
        h=a['href'].strip(); t=a.get_text(' ',strip=True); l=h.lower(); lk.append((h,t[:120])); add=''
        if l.startswith('mailto:'): add=unquote(h[7:].split('?')[0])
        elif l.startswith('tel:'): add='Tel: '+unquote(h[4:])
        elif 'wa.me/' in l or 'api.whatsapp.com' in l:
            m=re.search(r'(?:wa\.me/|phone=)\+?(\d{10,13})',l); add='WhatsApp: +'+m[1] if m else ''
        if add and re.sub(r'\W|tel','',add.lower())[-10:] not in re.sub(r'\W','',t.lower()): a.append(' '+add)
    return dict(url=url,kind=kind,title=title,text=so.get_text('\n',strip=True)[:80000],links=[t for h,t in lk if 3<len(t)<=100]),lk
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
                if x.status_code==200 and len(b)<3000 and b'incident ID' in b and b"can't be displayed" in b: d['err']='refused by the website'; break
                if x.status_code==200: res=(x,b); break
                d['err']=f'HTTP {x.status_code}'
                if x.status_code in(401,403,429): break
            except socket.gaierror: d['err']=d['err'] or 'domain not found' # keep the real reason when only the www variant is missing
            except requests.exceptions.SSLError: d['err']='certificate error'
            except Exception as e: d['err']=type(e).__name__
        if not res: return d
        d['err']=''; x,b=res; p,lk=page(b,x.url,'home'); d['pages'].append(p); host=dom(x.url); seen={x.url.rstrip('/')}; todo=[]
        for kind,n,rx in KINDS:
            c=[]
            for a,t in lk:
                try: u=urljoin(x.url,a).split('#')[0]; pu=urlparse(u)
                except ValueError: continue
                if pu.scheme not in('http','https') or dom(u)!=host or re.search(r'\.(pdf|jpe?g|png|webp|docx?|xlsx?|pptx?|zip|mp4)$',pu.path.lower()): continue
                k=(t+' | '+pu.path).lower()
                if re.search(rx,k) and not re.search(r'former|alumni|login|news|event|gallery|calendar',k) and u.rstrip('/') not in seen: seen.add(u.rstrip('/')); c.append((not re.search(rx,t.lower()),len(t),u))
            keep=sorted(c)[:n]; todo+=[(kind,u) for *_,u in keep]
        for kind,u in todo:
            try:
                if not rp.can_fetch(UA,u): continue
                time.sleep(1); y,b=get(s,u)
                if y.status_code in(403,429): break
                if y.status_code==200 and 'html' in y.headers.get('content-type','html'): d['pages'].append(page(b,y.url,kind)[0])
            except Exception: pass
        return d
    finally: s.close()
ROLES=[('Fax',r'\bfax\b'),('Anti-ragging / grievance',r'ragging|grievance|harass|\bicc\b|posh|ombuds|women cell'),('Vice principal',r'vice[- ]?principal'),
 ('Placement / TPO',r'placement|\bt\.?p\.?o\b|\btnp\b|t&p'),('Admissions',r'admission|counsell?ing|enquir|inquir'),('Principal',r'principal'),('Hostel',r'hostel|warden'),
 ('Exam cell',r'\bexam|controller of|\bcoe\b'),('Library',r'librar'),('HOD',r'\bh\.?o\.?d\b|head of (?:the )?dep'),('Registrar',r'registrar'),
 ('Chairman / management',r'chairman|chairperson|secretary|correspondent|trustee|president|founder|\bceo\b'),('Director',r'director'),('Accounts',r'accounts?\b|accountant'),
 ('Transport',r'transport'),('WhatsApp',r'whatsapp'),('Toll free',r'toll[- ]?free'),('Office',r'\boffice\b|reception|\binfo\b')]
def role(t,skip=('Fax','WhatsApp','Toll free')):
    for n,r in ROLES:
        if n in skip: continue
        if re.search(r,t,re.I): return n
    return ''
CT=re.compile(r'phone|\bph\b|tele?\b|mobile|\bmob\b|\bcell\b|call|contact|office|fax|landline|toll|whatsapp|helpline|☎|📞|✆|\bM\s*:|\bP\s*:|\bT\s*:',re.I)
PN=re.compile(r'(?<![\w/-])(?<!\d\.)(\+?\(?\d(?:[\d\s()\-–]|\.(?=\d)){5,18}\d)(?!\w)')
def phones(x,ctx):
    for m in PN.finditer(x):
        raw=m[1]
        parts=re.findall(r'(?:\+?91[\s\-–]*)?[6-9]\d{4}[\s\-–]?\d{5}(?!\d)',raw) if len(re.sub(r'\D','',raw))>13 else [raw]
        for r in parts:
            if re.fullmatch(r'\s*(?:\d{1,2}[-.]\d{1,2}[-.]\d{4}|(?:19|20)\d\d\s*[-–]\s*(?:19|20)?\d\d)\s*',r): continue
            n=re.sub(r'\D','',r)
            if n.startswith('1800') and 10<=len(n)<=11: yield n[:4]+' '+n[4:7]+' '+n[7:],n; continue
            cc=n.startswith('91') and len(n)==12; z=n.startswith('0'); n=n[2:] if cc else n.lstrip('0')
            if len(set(n))<3 or n in '01234567890123456789' or n in '9876543210': continue
            if len(n)==10 and n[0] in '6789' and (cc or z or re.search(r'(?<!\d)[6-9]\d{4}[\s-]?\d{5}(?!\d)',r) or CT.search(ctx)): yield '+91 '+n,n
            elif len(n)==10 and (n[0] in '2345678' and (cc or z or CT.search(ctx)) or n[0]=='1' and (cc or z)): yield '+91 '+n,n
            elif 6<=len(n)<=8 and n[0] in '2345678' and not z and re.search(r'phone|\bph\b|\btel|landline|fax|contact no',ctx,re.I) and not re.search(r'pin|₹|rs\.?',ctx,re.I) and ' ' not in r.strip()[:3]: yield n+' (no area code)',n
DEG=r'(?:B\.? ?Tech|M\.? ?Tech|B\. ?E\b|M\. ?E\b|BE|ME|M\.? ?B\.? ?A|M\.? ?C\.? ?A|B\.? ?C\.? ?A|B\.? ?B\.? ?A|B\.? ?B\.? ?M|B\.? ?Com|M\.? ?Com|B\.? ?Sc|M\.? ?Sc|B\. ?A|M\. ?A|BA|MA|B\.? ?Ed|M\.? ?Ed|D\.? ?El\.? ?Ed|D\.? ?Ed|B\.? ?P\.? ?Ed|M\.? ?P\.? ?Ed|LL\.? ?B|LL\.? ?M|B\.? ?Pharm(?:acy|a)?|M\.? ?Pharm(?:acy|a)?|D\.? ?Pharm(?:acy|a)?|Pharm\.? ?D|MBBS|BDS|MDS|BAMS|B\.A\.M\.S|B\.H\.M\.S|M\.B\.B\.S|B\.D\.S|M\.D\.S|BHMS|BUMS|BPT|MPT|GNM|ANM|P\.? ?G\.? ?D\.? ?M|PGDCA|DCA|Ph\.? ?D|M\.? ?Phil|B\.? ?Voc|D\.? ?Voc|B\.? ?Arch|M\.? ?Arch|B\.? ?Des|B\.? ?Lib|M\.? ?Lib|BSW|MSW|BHM|BFA|MFA|Bachelor (?:of|in)|Master (?:of|in)|Masters? (?:of|in)|(?:Post[- ]?Graduate |P\.?G\.? |Advanced? )?Diploma (?:of|in)|Polytechnic)'
CO=re.compile(r'^\W*(?:(?:UG|PG|Integrated|Dual Degree|Department of|\d+[ -]Years?)\W+)?'+DEG+r'(?![a-z])(?!\.[A-Z]\b)',re.I); DX=re.compile(r'(?<![A-Za-z])'+DEG+r'(?![A-Za-z])')
BR=re.compile(r'^\W*(?:Department of |Dept\.? of )?((?:Computer Science|Information Technology|Information Science|Electronics|Electrical|Mechanical|Civil|Chemical|Artificial Intelligence|Bio-?technology|Automobile|Aeronautical|Aerospace|Agricultur\w+|Mining|Petroleum|Textile|Food|Instrumentation|Robotics|Mechatronics|Data Science|Cyber Security|Physics|Chemistry|Mathematics|Botany|Zoology|Commerce|Economics|English|Hindi|History|Political Science|Sociology|Psychology|Geography|Management Studies|Business Administration|Computer Applications)[A-Za-z&,()\-/ ]{0,60})$',re.I)
BAD=re.compile(r'\b(?:Dr|Prof|Mr|Mrs|Ms|Shri|Smt)\b\.?|result|syllabus|time ?table|exam|notice|notification|circular|date|schedule|semester|admission (?:open|form|20)|fee|apply|student|faculty|alumni|topper|rank|batch|recruit|click|download|scholar|lakh|council|cell\b|club|associat|lab\b|seminar|workshop|merit|\blists?\b|staff|letter|approval|affil|recognition|eligib|career|commonly|specialit|procedure|laborator|universit|dean|brochure|about|why |placement|department of [bm][a-z]{2}$|infrastructure|mandatory|document|report|video|photo|contact|welcome|read more|\bhod\b|viva|practical|appearing|\bneet\b|afflic|सूची|सूचना|परीक्षा|प्रवेश|परिणाम',re.I)
def courses(P):
    o={}; b={}
    for p in P:
        cand=[(l,1) for l in p['links']]+([(l,p['kind']=='courses') for l in p['text'].split('\n')] if p['kind'] in('courses','admission') else [])
        for l,ok in cand:
            l=re.sub(r'\s+',' ',l).strip(' .,:;|-–•»>*'); 
            l=re.sub(r'\s*[-–:]?\s*(?:(?:course|programme|program)s?\s+)?(?:details?|overview|admissions?(?: details?| process)?|offered)$','',l,flags=re.I).strip(' -–:|')
            if not 2<=len(l)<=95 or BAD.search(l) or re.search(r'@|http|\d{4}',l): continue
            if re.match(r'(?:Be|Me|Ma|be|me|ma|ba) ',l): continue
            if CO.match(l):
                if len(DX.findall(l))>2 and p['kind']!='courses': continue
                if re.fullmatch(r'(?:\W*'+DEG+r'\W*)+',l,re.I) and re.search(r'ph\.? ?d|phil',l,re.I) and len(DX.findall(l))>1: continue
                if len(l)<3 or l.lower() in('be','me','ma','ba','master of','bachelor of') and l not in('BE','ME','MA','BA'): continue
                o.setdefault(re.sub(r'[\W_]','',l.lower()),l)
            else:
                m=BR.match(l)
                if m and ok: b.setdefault(re.sub(r'\W','',m[1].lower()),m[1].strip())
    return list(o.values())[:80],list(b.values())[:50]
def mentioned(P):
    """Degrees named in ordinary sentences, used only when no course list was found. Staff qualifications are skipped."""
    o={}
    for p in P:
        for l in p['text'].split('\n'):
            if len(l)>400 or re.search(r'\b(?:Dr|Prof|Mr|Mrs|Ms|Shri|Smt)\b|ph\.? ?d|qualif|professor|lecturer|years? of experience|alumn',l,re.I): continue
            m=DX.findall(l)
            if re.search(r'college|institut|course|program|offer|admission|department',l,re.I) or (len(m)==1 and len(l)<25):
                for x in m:
                    k=re.sub(r'\W','',x).upper()
                    if k in('BE','ME','MA','BA') and '.' not in x and not re.search(r'course|program|offer|admission|degree',l,re.I): continue
                    if len(k)>1 and not k.startswith(('BACHELOR','MASTER','DIPLOMA','POST','PG')): o.setdefault(k,x.strip())
    return [v+' (mentioned on website)' for v in o.values()][:15]
JUNKE=re.compile(r'\.(png|jpe?g|gif|webp|svg|css|js)$|@(your|my|example|sample|test|dummy|demo|domain|email|company|website|sitename)[a-z-]*\.|^(your|user|name|abc|xyz|someone|username)[a-z]*@|sentry|wixpress',re.I)
def extract(d):
    P=d['pages']; E={}; T={}; N=C.Counter(); addr=''; hidden=0; h=base(urlparse(P[0]['url']).netloc) if P else ''
    for p in P:
        t=deob(p['text']); t=re.sub(r'(\+91[\s\-–]*|\b0\d{2,4}\s*[-–]\s*)\n\s*(?=\d)',r'\1',t); L=[x.strip() for x in t.split('\n') if x.strip()]
        hidden+=t.count('[email\xa0protected]')+t.count('[email protected]')
        for i,x in enumerate(L):
            near=[x]+[L[j] for j in(i-1,i-2,i+1,i-3) if 0<=j<len(L) and len(L[j])<90]; ctx=' '.join(L[max(0,i-1):i+1])
            has=False
            def lab(pos,tok):
                if len(x)<160: r=role(x)
                else: r=role(x[max(0,pos-60):pos])
                if r and r!='Office': return r,2
                for q in near[1:]:
                    if (EM.search(q) and tok=='@') or (tok=='#' and len(re.sub(r'\D','',q))>=10 and not role(q)): continue
                    y=role(q)
                    if y: return y,1
                return (r,1) if r else ('',0)
            nm=''
            for q in near[:4]:
                m=NM.match(q)
                if m and nice(m[1]): nm=nice(m[1]); break
            for m in EM.finditer(x):
                e=m[0].lower().strip('.-'); 
                if JUNKE.search(e) and base(e.split('@')[1])!=h: continue
                r=role(re.sub(r'[._-]',' ',e.split('@')[0])); s=3
                if not r: r,s=lab(m.start(),'@')
                if e not in E or s>E[e][2]: E[e]=[r,nm if s else '',s,p['url']]
            for f,n in phones(x,ctx):
                k=n[-8:] if len(n)>8 else n; j=x.find(f[-4:]); r,s=lab(max(j,0),'#'); b4=(L[i-1] if i and len(L[i-1])<25 else '')+' '+x[max(0,j-28):max(j,0)]
                for w,q in(('Fax',r'fax[^A-Za-z]*(?:no|number)?[^A-Za-z]*$'),('WhatsApp',r'whats ?app[^A-Za-z]*(?:no|number|us|on)?[^A-Za-z]*$')):
                    if re.search(q,b4,re.I): r=w if w=='Fax' or not r else r+' (WhatsApp)'; s=max(s,2)
                if n.startswith('1800'): r=(r+' (toll free)') if r else 'Toll free'
                if not s and p['kind'] in('placement','admission'): r={'placement':'Listed on placement page','admission':'Listed on admissions page'}[p['kind']]
                if k not in T or s>T[k][3]: T[k]=[f,r,nm if s else '',s,p['url']]
            if PL.match(x):
                for j,w in((i-1,3),(i+1,2)):
                    if 0<=j<len(L):
                        m=NM.match(L[j]); y=nice(m[1]) if m else ''
                        if y: N[y]+=w
            if not addr and re.search(r'(?<!\d)[1-8]\d{2}\s?\d{3}(?!\d)',x) and re.search(r'pin|dist|road|nagar|state|india|[-–]\s*\d{3}\s?\d{3}|'+re.escape(d['state'].lower())+'|'+re.escape(d['dist'].lower()),' '.join(L[max(0,i-2):i+1]).lower()):
                a=x if len(x)>45 else ', '.join(q for q in L[max(0,i-3):i+1] if len(q)<120 and not re.search(r'@|phone|contact|home|follow|quick',q,re.I))
                if 20<len(a)<300 and not re.search(r'₹|rs\.|fee',a,re.I): addr=re.sub(r'\s+',' ',a)
    d['emails']=[dict(v=e,role=a[0],name=a[1],src=a[3]) for e,a in sorted(E.items(),key=lambda k:-k[1][2])]
    d['phones']=[dict(v=a[0],role=a[1],name=a[2],src=a[4]) for a in sorted(T.values(),key=lambda a:-a[3])]
    b=N.most_common(2); d['principal']=b[0][0] if b and (len(b)==1 or b[0][1]>b[1][1]) else ''
    d['courses'],d['depts']=courses(P); d['courses']=d['courses'] or mentioned(P); d['address']=addr; d['hidden_emails']=hidden; d['chars']=sum(len(p['text']) for p in P)
    d['srcs']=[p['url'] for p in P]
    if P:
        tl=' '.join(p['title']+' '+p['text'] for p in P).lower(); d['spam']=bool(SPAM.search((P[0]['title']+' '+P[0]['text'])[:4000]))
        w=set(re.findall('[a-z]{5,}',d['name'].lower()))-STOPW; d['name_on_site']=any(x in tl for x in w) if w else None
    del d['pages']; return d
def group(rs):
    cache={}; out=[]; bad=0
    for r in rs:
        if r['web'] not in cache:
            if bad>=4: cache[r['web']]=dict(pages=[],err=last) # the same portal failed 4 times in a row: do not knock hundreds of times more
            else:
                if cache: time.sleep(1)
                cache[r['web']]=fetch(r['web']); last=cache[r['web']]['err']; bad=bad+1 if last in('ConnectTimeout','ReadTimeout','ConnectionError','refused by the website') else 0
        f=cache[r['web']]
        try: out.append(extract(dict(r,pages=f['pages'],err=f['err'])))
        except Exception as e: out.append(dict(r,err='extract '+repr(e)[:80]))
    return out,[dict(web=k,**v) for k,v in cache.items()]
def main():
    a=argparse.ArgumentParser(); a.add_argument('book'); a.add_argument('out'); a.add_argument('--shard',default='0/1'); a.add_argument('--threads',type=int,default=20); a.add_argument('--sample',type=int,default=0); a=a.parse_args()
    if os.name=='nt':
        import ctypes; k32=ctypes.windll.kernel32; k32.GetCurrentProcess.restype=ctypes.c_void_p; k32.SetPriorityClass(ctypes.c_void_p(k32.GetCurrentProcess()),0x4000)
    os.makedirs(a.out,exist_ok=True); k,m=map(int,a.shard.split('/')); fn=os.path.join(a.out,f'data{k}.jsonl'); done=set()
    if os.path.exists(fn):
        for l in open(fn,encoding='utf8'):
            try: done.add(json.loads(l)['code'])
            except ValueError: pass
    wb=openpyxl.load_workbook(a.book,read_only=True,data_only=True); short={r[0] for r in wb['Shortlist'].iter_rows(min_row=2,values_only=True)}
    G=C.defaultdict(list); shared=C.Counter()
    for r in wb['All colleges'].iter_rows(min_row=2,values_only=True):
        if r[4]:
            g=dom(r[4]); shared[g]+=1
            if r[0] not in done and zlib.crc32(g.encode())%m==k: G[g].append(dict(code=r[0],name=r[1],state=r[2],dist=r[3],web=r[4],short=r[0] in short))
    wb.close()
    for g in G:
        for r in G[g]: r['shared']=shared[g]
    jobs=sorted(G.values(),key=lambda v:(not a.sample and not any(r['short'] for r in v),zlib.crc32(('t' if a.sample else '').encode()+v[0]['code'].encode())))
    if a.sample: jobs=jobs[:a.sample]
    N=sum(map(len,jobs)); T=time.time(); c=0; stop=os.path.join(a.out,'STOP'); print(f'shard {a.shard}: {N} colleges on {len(jobs)} sites, {len(done)} already done',flush=True)
    it=iter(jobs); run=set(); last=T
    with ThreadPoolExecutor(a.threads) as ex, open(fn,'a',encoding='utf8') as f, open(os.path.join(a.out,f'pages{k}.jsonl.gz'),'ab') as z:
        while True:
            while len(run)<a.threads*2 and not os.path.exists(stop):
                j=next(it,None)
                if j is None: break
                run.add(ex.submit(group,j))
            if not run: break
            ok,run=wait(run,return_when=FIRST_COMPLETED)
            for x in ok:
                o,pg=x.result(); z.write(gzip.compress(''.join(json.dumps(p,ensure_ascii=False)+'\n' for p in pg).encode('utf8','ignore')))
                f.write(''.join(json.dumps(d,ensure_ascii=False)+'\n' for d in o)); c+=len(o)
            z.flush(); f.flush()
            if time.time()-last>60: last=time.time(); print(f'{time.strftime("%H:%M")} {c}/{N} done, {c/(time.time()-T)*60:.0f}/min',flush=True)
    print(f'finished {c}/{N} in {time.time()-T:.0f}s',flush=True)
if __name__=='__main__': main()
