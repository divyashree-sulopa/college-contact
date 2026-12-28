"""Resumable institutional-contact recovery. Never modifies the source workbooks."""
import argparse, csv, io, ipaddress, json, os, re, socket, sqlite3, tempfile, time
from collections import Counter, defaultdict
from datetime import datetime, timezone
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import urlencode, urljoin, urlsplit, urlunsplit
from urllib.request import Request, build_opener, HTTPRedirectHandler, ProxyHandler
from urllib.error import HTTPError, URLError
from urllib.robotparser import RobotFileParser
import openpyxl
from update_input import backup_workbook, recovery_annotations

UA = "CollegeInstitutionContactReader/1.0"
EMAIL = re.compile(r"[A-Z0-9][A-Z0-9._%+\-]*@[A-Z0-9.-]+\.[A-Z]{2,}", re.I)
OFFICE = re.compile(r"\b(?:office|reception|enquir(?:y|ies)|inquir(?:y|ies)|admissions?|helpdesk|registrar|placement|tpo|college contact|institution contact|toll[ -]?free|switchboard|administration|main office)\b", re.I)
PHONE_LABEL = re.compile(r"\b(?:telephone|phone|tel|landline|contact(?: number)?|toll[ -]?free)\b", re.I)
ROLE_MAIL = re.compile(r"^(?:info|office|contact|admissions?|enquir(?:y|ies)|inquir(?:y|ies)|helpdesk|reception|principal|registrar|college|placement|tpo|admin|administration|director)(?:[._+\-]?[a-z0-9]{0,25})$", re.I)
NUM = re.compile(r"(?<![\w/])(?:\+91[\s.-]*)?(?:\(?0?\d{2,5}\)?[\s.-]*)?\d{3,5}[\s.-]?\d{3,5}(?![\w/])")
DISALLOWED = re.compile(r"\bfax\b|\bpersonal\b|\bwhatsapp\b|\b(?:dr|prof|mr|mrs|ms)\.?\s+[A-Z]|\b(?:faculty|student|alumni|hostel|library|exam cell)\b", re.I)
BADWORDS = {'college','university','institution','institute','of','the','and','for','arts','science','sciences','degree','government','govt','education','engineering','technology','management','india','mahavidyalaya','women','school'}
OFFICIAL_TLDS = ('.ac.in','.edu.in','.gov.in','.nic.in','.edu')
REDIRECTS = {301,302,303,307,308}
MAX_BYTES = 8*1024*1024

def now(): return datetime.now(timezone.utc).isoformat()
def txt(v): return str(v or '').strip()
def code(v): return txt(v).upper()
def records(path, sheet):
    w=openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        it=w[sheet].iter_rows(values_only=True)
        h=[txt(x) for x in next(it)]
        for row in it:
            yield dict(zip(h,row))
    finally: w.close()

def has_verified_contact(value):
    lines=[line.strip() for line in txt(value).splitlines() if line.strip()]
    return any(not line.startswith('Candidate (unverified):') for line in lines)

def normalize_phone(value):
    d=re.sub(r"\D","",value)
    if len(d)==12 and d.startswith('91'): d=d[2:]
    if d.startswith('1800') and 10<=len(d)<=11: return d
    if d.startswith('0') and len(d)==11: d=d[1:]
    if len(d)!=10 or len(set(d))<4 or d[0] in '01': return ''
    return '+91 '+d

def institutional_emails(s):
    result=set()
    for e in EMAIL.findall(s):
        e=e.lower()
        local,domain=e.split('@',1)
        if ROLE_MAIL.fullmatch(local) and not domain.startswith(('example.','test.','dummy.')):
            result.add(e)
    return result

def office_phones(s, official_field=False, contact_page=False):
    result=set()
    for line in s.splitlines():
        if DISALLOWED.search(line): continue
        # Never collect an unlabeled number scraped from a page. For explicitly
        # supplied official directory fields, the column itself supplies context.
        if not (official_field or OFFICE.search(line) or (contact_page and PHONE_LABEL.search(line))): continue
        for raw in NUM.findall(line):
            v=normalize_phone(raw)
            if v: result.add(v)
    return result

def candidates(email='', phone='', official_field=False, contact_page=False):
    return [('email',v) for v in sorted(institutional_emails(email))]+[('phone',v) for v in sorted(office_phones(phone,official_field,contact_page))]

class Store:
    def __init__(self, directory):
        directory.mkdir(parents=True,exist_ok=True)
        self.directory=directory
        self.db=sqlite3.connect(directory/'recovery.sqlite3')
        self.db.executescript("""
        CREATE TABLE IF NOT EXISTS contact(code TEXT,kind TEXT,value TEXT,source TEXT,stage TEXT,review TEXT,created TEXT,PRIMARY KEY(code,kind,value,source));
        CREATE TABLE IF NOT EXISTS attempt(code TEXT,stage TEXT,status TEXT,detail TEXT,created TEXT,PRIMARY KEY(code,stage));
        """)
    def add(self,c,pairs,source,stage,review):
        for k,v in pairs:
            self.db.execute("INSERT OR IGNORE INTO contact VALUES(?,?,?,?,?,?,?)",(c,k,v,source,stage,review,now()))
    def mark(self,c,stage,status,detail=''):
        self.db.execute("INSERT OR REPLACE INTO attempt VALUES(?,?,?,?,?)",(c,stage,status,detail[:1000],now()))
        self.db.commit()
    def attempted(self,c,stage):
        return self.db.execute("SELECT status FROM attempt WHERE code=? AND stage=?",(c,stage)).fetchone()
    def coverage(self,c):
        return {x[0] for x in self.db.execute("SELECT DISTINCT kind FROM contact WHERE code=?",(c,))}
    def commit(self): self.db.commit()

def offline(base, combined, store):
    pending={}
    for r in records(base,'All colleges'):
        c=code(r['AISHE code'])
        if c and not has_verified_contact(r['Phone numbers (whose)']) and not has_verified_contact(r['Emails (whose)']):
            pending[c]={'aishe_code':c,'college_name':txt(r['College name']),'state':txt(r['State']),'district':txt(r['District']),'website':txt(r['Website']),'university':txt(r['Affiliated university']),'original_result':txt(r['Result'])}
    overlaps=set()
    for sheet in ('Shortlist','Autonomous contacts'):
        for r in records(base,sheet):
            c=code(r.get('AISHE code'))
            if c not in pending: continue
            e=txt(r.get('Official email')); p=txt(r.get('Phone'))
            if e or p: overlaps.add(c)
            store.add(c,candidates(e,p,official_field=True),f'{base.name} / {sheet} / {c}','existing_sheet','existing source; confirm currency')
    combined_overlaps=set()
    if combined:
        for r in records(combined,'All colleges'):
            c=code(r.get('AISHE code'))
            if c not in pending: continue
            e=txt(r.get('Emails (whose)')); p=txt(r.get('Phone numbers (whose)'))
            if e or p: combined_overlaps.add(c)
            store.add(c,candidates(e,p),f'{combined.name} / All colleges / {c}','existing_combined','existing source; confirm currency')
    store.commit()
    print(f"Missing records: {len(pending)}; combined overlap: {len(combined_overlaps)}; other tabs overlap: {len(overlaps)}; unique overlap: {len(combined_overlaps|overlaps)}",flush=True)
    return pending

def ingest_directory(path, pending, store):
    with path.open(encoding='utf-8-sig',newline='') as f:
        reader=csv.DictReader(f)
        required={'aishe_code','official_email','office_phone','source_url'}
        if not required.issubset(reader.fieldnames or []): raise ValueError(f"{path}: required columns {sorted(required)}")
        for r in reader:
            c=code(r['aishe_code']); source=txt(r['source_url'])
            if c not in pending or not source.startswith(('http://','https://')): continue
            store.add(c,candidates(txt(r['official_email']),txt(r['office_phone']),official_field=True),source,'directory_import','user-supplied official directory; verify source')
    store.commit()

def official_url(url):
    try:
        p=urlsplit(url); h=(p.hostname or '').lower()
        return p.scheme in ('http','https') and h.endswith(OFFICIAL_TLDS)
    except ValueError: return False

def original_restricted(r):
    return bool(re.search(r'HTTP (?:401|403|429)|robots\.txt|blocked|refused',r['original_result'],re.I))

def same_host(a,b):
    try: return (urlsplit(a).hostname or '').removeprefix('www.')==(urlsplit(b).hostname or '').removeprefix('www.')
    except ValueError: return False

def public_url(url):
    p=urlsplit(url)
    if p.scheme not in ('http','https') or not p.hostname or p.username or p.password or p.port not in (None,80,443): raise ValueError('Unsupported URL')
    ips=socket.getaddrinfo(p.hostname,p.port or (443 if p.scheme=='https' else 80),type=socket.SOCK_STREAM)
    if not ips or any(not ipaddress.ip_address(x[4][0].split('%')[0]).is_global for x in ips): raise ValueError('Non-public destination')
    return urlunsplit((p.scheme,p.netloc,p.path or '/',p.query,''))

class NoRedirect(HTTPRedirectHandler):
    def redirect_request(self,*args,**kwargs): return None

class Fetcher:
    def __init__(self):
        self.opener=build_opener(ProxyHandler({}),NoRedirect())
        self.robots={}
        self.last={}
    def request(self,url,limit=MAX_BYTES):
        url=public_url(url); host=urlsplit(url).hostname
        time.sleep(max(0,1.5-(time.monotonic()-self.last.get(host,0))))
        self.last[host]=time.monotonic()
        try:
            resp=self.opener.open(Request(url,headers={'User-Agent':UA,'Accept':'text/html,application/pdf,text/plain'}),timeout=12)
        except HTTPError as err: resp=err
        with resp:
            status=resp.code; headers=resp.headers
            if status!=200: return status,headers,b''
            content=resp.read(limit+1)
            if len(content)>limit: raise ValueError('Response exceeds download limit')
            return status,headers,content
    def allowed(self,url):
        p=urlsplit(url); origin=f'{p.scheme}://{p.netloc}'
        if origin not in self.robots:
            try:
                status,_,body=self.request(origin+'/robots.txt',256*1024)
                if status in (404,410): rules=RobotFileParser(); rules.parse([])
                elif status==200:
                    rules=RobotFileParser(); rules.parse(body.decode('utf-8','replace').splitlines())
                else: rules=None
            except (OSError,ValueError,URLError): rules=None
            self.robots[origin]=rules
        rp=self.robots[origin]
        return rp is not None and rp.can_fetch(UA,url)
    def fetch(self,url,allow_external=False):
        for _ in range(4):
            url=public_url(url)
            if not allow_external and not official_url(url): raise ValueError('Non-institutional domain; manual review required')
            if not self.allowed(url): raise ValueError('Robots policy unavailable or disallows access')
            status,h,b=self.request(url)
            if status in REDIRECTS and h.get('Location'):
                target=urljoin(url,h['Location'])
                if urlsplit(target).hostname!=urlsplit(url).hostname and allow_external: raise ValueError('Manual source redirects off host')
                url=target; continue
            if status!=200: raise ValueError(f'HTTP {status}')
            return url,h.get_content_type(),b
        raise ValueError('Too many redirects')

class Page(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True); self.parts=[]; self.links=[]; self.skip=0; self.in_title=False; self.title=[]; self.anchor=None
    def handle_starttag(self,tag,attrs):
        z=dict(attrs)
        if tag in ('script','style','noscript'): self.skip+=1
        if tag=='title': self.in_title=True
        if tag in ('p','div','li','tr','br','h1','h2','h3','footer','section'): self.parts.append('\n')
        if tag=='a' and z.get('href'): self.anchor=[z['href'],'']
    def handle_endtag(self,tag):
        if tag in ('script','style','noscript') and self.skip: self.skip-=1
        if tag=='title': self.in_title=False
        if tag=='a' and self.anchor:
            h,t=self.anchor; self.links.append((h,t))
            if h.startswith('mailto:'): self.parts.append(' '+h[7:].split('?')[0]+' ')
            if h.startswith('tel:'): self.parts.append(' Phone: '+h[4:]+' ')
            self.anchor=None
        if tag in ('p','div','li','tr','h1','h2','h3','footer','section'): self.parts.append('\n')
    def handle_data(self,s):
        if self.skip: return
        self.parts.append(s)
        if self.in_title: self.title.append(s)
        if self.anchor: self.anchor[1]+=s
    @property
    def text(self): return ''.join(self.parts)

def tokens(s): return set(re.findall(r'[a-z0-9]{3,}',s.lower()))-BADWORDS

def identity(r,title,body):
    # Conservative match to the specific institution, not merely the university.
    names=tokens(r['college_name']); title_tokens=tokens(title)
    if not names: return False
    match=len(names & title_tokens)/len(names)
    local=tokens(r['district'])|tokens(r['state'])
    return match>=0.75 and bool(local & tokens(body))

def search_brave(r,key,count):
    q=f"{r['college_name']} {r['district']} {r['state']} official college contact mandatory disclosure"
    qs=urlencode({'q':q[:580],'count':count,'country':'IN','safesearch':'strict','result_filter':'web'})
    op=build_opener(NoRedirect())
    req=Request('https://api.search.brave.com/res/v1/web/search?'+qs,headers={'X-Subscription-Token':key,'Accept':'application/json'})
    with op.open(req,timeout=25) as response: data=json.load(response)
    return [v['url'] for v in data.get('web',{}).get('results',[]) if isinstance(v.get('url'),str) and official_url(v['url'])]

def visit(r,url,fetcher,store,manual=False):
    stage='public_source'; pages=[url]; visited=set(); found=0
    while pages and len(visited)<4:
        u=pages.pop(0)
        if u in visited: continue
        visited.add(u)
        try:
            final,typ,b=fetcher.fetch(u,manual)
            if typ=='application/pdf' or b[:5]==b'%PDF-':
                # Documents can list many institutions; leave results for review.
                from pypdf import PdfReader
                pdf=PdfReader(io.BytesIO(b))
                title=txt((pdf.metadata or {}).get('/Title'))
                body='\n'.join((p.extract_text() or '') for p in pdf.pages[:12])
                if not identity(r,title,body): continue
                pairs=candidates(body,body,contact_page=False)
            else:
                if typ not in ('text/html','application/xhtml+xml'): continue
                pg=Page(); pg.feed(b.decode('utf-8','replace')); body=pg.text
                title=' '.join(pg.title)
                if not identity(r,title,body): continue
                pairs=candidates(body,body,contact_page=bool(re.search(r'contact|reach|enquir',final,re.I)))
                for h,t in pg.links:
                    dest=urljoin(final,h)
                    if urlsplit(dest).hostname!=urlsplit(final).hostname or not re.search(r'contact|reach|admission|mandatory disclosure|prospectus',t+' '+h,re.I): continue
                    if dest not in visited and dest not in pages: pages.append(dest)
            store.add(r['aishe_code'],pairs,final,stage,'candidate; review institution and exact contact before use')
            store.commit(); found+=len(pairs)
        except Exception as exc:
            print(f"  {r['aishe_code']} source skipped: {type(exc).__name__}: {str(exc)[:120]}",flush=True)
    return found

def read_urls(path):
    out=defaultdict(list)
    if path:
        with path.open(encoding='utf-8-sig',newline='') as f:
            for r in csv.DictReader(f):
                c=code(r.get('aishe_code')); u=txt(r.get('source_url'))
                if c and u.startswith(('http://','https://')): out[c].append(u)
    return out

def sync_master(path,store,pending=None):
    """Persist the SQLite recovery state in the India master workbook and verify it."""
    original_stamp=(path.stat().st_mtime_ns,path.stat().st_size)
    contacts=defaultdict(list); attempts=defaultdict(list)
    for row in store.db.execute('SELECT code,kind,value,source,stage,review FROM contact ORDER BY code,kind,value,source'):
        contacts[row[0]].append(row[1:])
    for row in store.db.execute('SELECT code,stage,status,detail FROM attempt ORDER BY code,stage'):
        attempts[row[0]].append(row[1:])
    w=openpyxl.load_workbook(path)
    if 'All colleges' not in w.sheetnames: raise ValueError(f'{path} has no All colleges sheet')
    s=w['All colleges']
    headers={txt(c.value):c.column for c in s[1]}
    required=('AISHE code','Phone numbers (whose)','Emails (whose)','Result','Pages read')
    missing=[h for h in required if h not in headers]
    if missing: raise ValueError(f'{path}: missing All colleges columns {missing}')
    rows=defaultdict(list)
    for i in range(2,s.max_row+1):
        c=code(s.cell(i,headers['AISHE code']).value)
        if c: rows[c].append(i)
    pending=pending or {}
    expected=set(contacts)|set(attempts)|set(pending)
    unknown=expected-set(rows)
    if unknown:
        raise ValueError(f'Recovery database contains AISHE codes absent from {path}: {", ".join(sorted(unknown)[:10])}')
    changes={}
    columns={
        'Phone numbers (whose)':headers['Phone numbers (whose)'],
        'Emails (whose)':headers['Emails (whose)'],
        'Result':headers['Result'],
        'Pages read':headers['Pages read'],
    }
    for c in expected:
        for i in rows[c]:
            current={name:s.cell(i,col).value for name,col in columns.items()}
            updated=recovery_annotations(current,contacts.get(c,[]),attempts.get(c,[]),pending=c in pending)
            for name,value in updated.items():
                if value!=current[name]:
                    changes[(i,columns[name])]=value
    if not changes:
        w.close()
        return 0
    if (path.stat().st_mtime_ns,path.stat().st_size)!=original_stamp:
        w.close()
        raise RuntimeError(f'{path} changed while recovery updates were being prepared')
    sheetnames=list(w.sheetnames)
    backup_workbook(path,Path(__file__).resolve().parent/'full',force=True)
    fd,tmp=tempfile.mkstemp(prefix=f'.{path.stem}.recovery-',suffix='.xlsx',dir=path.parent)
    os.close(fd)
    try:
        for (i,j),value in changes.items(): s.cell(i,j).value=value
        w.save(tmp); w.close()
        verify_master(tmp,sheetnames,changes)
        if (path.stat().st_mtime_ns,path.stat().st_size)!=original_stamp:
            raise RuntimeError(f'{path} changed before the recovery workbook could be installed')
        os.replace(tmp,path)
        verify_master(path,sheetnames,changes,updated=True)
    finally:
        if os.path.exists(tmp): os.unlink(tmp)
    return len(changes)

def verify_master(path,sheetnames,changes,updated=False):
    """Check changed cells in one streaming pass; read-only random access rescans the sheet."""
    expected=defaultdict(dict)
    for (row,column),value in changes.items(): expected[row][column]=value
    w=openpyxl.load_workbook(path,read_only=True,data_only=False)
    try:
        if w.sheetnames!=sheetnames:
            raise RuntimeError('Updated master workbook worksheet list verification failed' if updated else 'Saved workbook worksheet list differs from the master')
        s=w['All colleges']; last=max(expected)
        for i,row in enumerate(s.iter_rows(min_row=2,max_row=last,values_only=True),2):
            for column,value in expected.get(i,{}).items():
                actual=row[column-1] if len(row)>=column else None
                if actual!=value:
                    label='Updated master' if updated else 'Workbook save'
                    raise RuntimeError(f'{label} verification failed at All colleges row {i}, column {column}')
    finally: w.close()

LEGACY_CSVS=('attempts.csv','college_status.csv','contact_candidates.csv','recovered_colleges.csv','unresolved.csv')

def remove_legacy_csvs(directory):
    removed=[]
    for name in LEGACY_CSVS:
        p=directory/name
        if p.exists():
            p.unlink()
            removed.append(name)
    return removed

def report(pending,store):
    c=Counter()
    for ident in pending:
        contacts=list(store.db.execute('SELECT kind,value,source,stage,review FROM contact WHERE code=? ORDER BY kind,value,source',(ident,)))
        emails=sorted({v for k,v,*_ in contacts if k=='email'})
        phones=sorted({v for k,v,*_ in contacts if k=='phone'})
        status='both candidates' if emails and phones else 'email only' if emails else 'phone only' if phones else 'unresolved'
        c[status]+=1
    print('Recovery candidate coverage (workbook only):',dict(c),flush=True)
    return c

def main():
    a=argparse.ArgumentParser(description=__doc__)
    a.add_argument('--india',type=Path,default=Path('India colleges state-wise.xlsx'))
    a.add_argument('--combined',type=Path,default=Path('All colleges with contacts.xlsx'))
    a.add_argument('--out',type=Path,default=Path('recovery'))
    a.add_argument('--directories',type=Path,action='append',default=[])
    a.add_argument('--source-urls',type=Path,help='CSV of reviewed official URLs, aishe_code,source_url')
    a.add_argument('--online',action='store_true',help='Enable public source fetching; off by default')
    a.add_argument('--search',action='store_true',help='Enable Brave API; requires key and explicit request budget')
    a.add_argument('--max-searches',type=int,default=0,help='Maximum API requests this run')
    a.add_argument('--limit',type=int,default=100,help='Maximum online colleges per run')
    a.add_argument('--retry',action='store_true',help='Reconsider previously attempted online colleges')
    args=a.parse_args()
    if args.search and (not args.online or args.max_searches<=0 or not os.environ.get('BRAVE_SEARCH_API_KEY')): a.error('--search requires --online, positive --max-searches and BRAVE_SEARCH_API_KEY')
    if args.limit<1: a.error('--limit must be positive')
    store=Store(args.out)
    try:
        pending=offline(args.india,args.combined if args.combined.exists() else None,store)
        print(f"Saved recovery data to {args.india}: {sync_master(args.india,store,pending)} cells updated",flush=True)
        for p in args.directories: ingest_directory(p,pending,store)
        if args.directories: sync_master(args.india,store,pending)
        if args.online:
            urls=read_urls(args.source_urls); fetcher=Fetcher(); n=0; searches=0; checkpoint=0
            for c,r in pending.items():
                if (args.out/'STOP').exists() or n>=args.limit: break
                if store.coverage(c)=={'email','phone'}: continue
                stage='online_search' if args.search else 'online_sources'
                if not args.retry and store.attempted(c,stage): continue
                queue=[(u,True) for u in urls.get(c,[]) if not (original_restricted(r) and same_host(u,r['website']))]
                if official_url(r['website']) and not original_restricted(r) and not re.search(r'domain not found|unrelated or spam',r['original_result'],re.I): queue.append((r['website'],False))
                # No network work without an official URL or explicitly enabled search.
                if not queue and not args.search: continue
                if args.search and searches>=args.max_searches: break
                n+=1
                print(f'Online college {n}/{args.limit}: {c}',flush=True)
                for u,manual in queue[:3]:
                    if (args.out/'STOP').exists(): break
                    visit(r,u,fetcher,store,manual)
                if args.search and store.coverage(c)!={'email','phone'} and not (args.out/'STOP').exists():
                    if searches>=args.max_searches: break
                    searches+=1
                    try:
                        for u in search_brave(r,os.environ['BRAVE_SEARCH_API_KEY'],5)[:3]:
                            if original_restricted(r) and same_host(u,r['website']): continue
                            visit(r,u,fetcher,store)
                            if store.coverage(c)=={'email','phone'} or (args.out/'STOP').exists(): break
                        time.sleep(1.5)
                    except (HTTPError,URLError,ValueError,TimeoutError) as e:
                        print(f'Search halted: {type(e).__name__}: {str(e)[:120]}',flush=True)
                        break
                if (args.out/'STOP').exists(): break
                store.mark(c,stage,'candidate' if store.coverage(c) else 'unresolved')
                checkpoint+=1
                if checkpoint>=20:
                    print(f'Periodic master save: {sync_master(args.india,store,pending)} cells updated',flush=True)
                    checkpoint=0
        report(pending,store)
        changed=sync_master(args.india,store,pending)
        removed=remove_legacy_csvs(args.out)
        print(f'Verified final master save: {args.india}; {changed} cells updated',flush=True)
        if removed: print('Removed obsolete recovery exports after verification:',', '.join(removed),flush=True)
    finally:
        store.db.close()
if __name__=='__main__': main()
