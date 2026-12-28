"""One Excel, one sheet: every college from the India list and the AICTE list that has a phone or email. A college in both lists appears once. Run again any time to refresh."""
import sys,os,json,glob,time,shutil,collections as C,openpyxl,xlsxwriter
sys.dont_write_bytecode=True; HERE=os.path.dirname(os.path.abspath(__file__)); os.chdir(HERE)
from update_input import merge,cut,item,status,freebies
OUT='All colleges with contacts.xlsx'; AD='D:/AICTE colleges'
if os.name=='nt':
    import ctypes; k=ctypes.windll.kernel32; k.GetCurrentProcess.restype=ctypes.c_void_p; k.SetPriorityClass(ctypes.c_void_p(k.GetCurrentProcess()),0x4000)
def load(p):
    R={}
    for f in sorted(glob.glob(p)):
        for l in open(f,'rb'):
            try: d=json.loads(l); R[d['code']]=merge(R.get(d['code']),d)
            except ValueError: pass
    return R
good=lambda d: bool(d and not d['err'] and not d.get('spam') and (d.get('phones') or d.get('emails')))
H=[('S.No',7),('College name',50),('State',18),('District',18),('Found in',17),('Shortlisted',12),('Autonomous',12),('AISHE code',11),('AICTE ID',16),('AICTE category',24),('College type',22),('Management',26),('Affiliated university',36),('Website',32),('Courses offered',50),('Phone numbers (whose)',46),('Emails (whose)',46),('Principal (from website)',28),('Postal address',45),('Note',44)]
def main():
    if os.path.exists(OUT):
        try: os.rename(OUT,OUT)
        except PermissionError: print('Close "'+OUT+'" first, then run this again'); return 3
        m='full/combined_written.json'; now=[os.stat(OUT).st_mtime_ns,os.stat(OUT).st_size]
        if not os.path.exists(m) or json.load(open(m))!=now: shutil.copy2(OUT,'backup/combined, your version '+time.strftime('%d %b %H%M')+'.xlsx'); print('your edited version was copied to backup')
    R=load('full/data*.jsonl')
    for d in freebies('free'): R[d['code']]=merge(R.get(d['code']),d)
    S=load(AD+'/full/data*.jsonl'); M=json.load(open(AD+'/matches.json',encoding='utf8')); Q=json.load(open(AD+'/matches_standalone.json',encoding='utf8')); rows=[]; n=C.Counter()
    A=[r for r in openpyxl.load_workbook(AD+'/original/AICTE_All_Institutes_WITH_CONTACTS.xlsx',read_only=True)['All AICTE Institutes'].iter_rows(min_row=2,values_only=True) if r[3]]
    link=C.defaultdict(list)
    for a in A:
        m=M.get(str(a[0]))
        if m and m['level']=='sure': link[m['code']].append(a)
    j=lambda xs: '\n'.join(dict.fromkeys(str(x) for x in xs if x)); used=set()
    # contacts kept in the Shortlist and Autonomous contacts tabs of the India file (found earlier or typed in)
    T={}; tabs=openpyxl.load_workbook('India colleges state-wise.xlsx',read_only=True,data_only=True); short=set(); auto=set()
    for t,box in(('Shortlist',short),('Autonomous contacts',auto)):
        it=tabs[t].iter_rows(values_only=True); h=[str(x or '') for x in next(it)]
        for r in it:
            if not r[0]: continue
            box.add(r[0]); g=lambda *n: next((str(r[h.index(x)]).strip() for x in n if x in h and r[h.index(x)]),''); x=T.setdefault(r[0],dict(p=[],e=[],n='',src=''))
            x['p']+=[v.strip() for v in g('Phone').split(' / ') if v.strip()]; x['e']+=[v.strip() for v in g('Official email').replace(',',' / ').split(' / ') if '@' in v]; x['n']=x['n'] or g('Principal','Principal / contact name'); x['src']=x['src'] or g('Source page')
    tabs.close(); dg=lambda v:''.join(ch for ch in v if ch.isdigit())[-10:]
    def info(d): return [cut(d['courses']),cut([item(x) for x in d['phones']]),cut([item(x) for x in d['emails']]),d.get('principal',''),d.get('address','')]
    for r in openpyxl.load_workbook('backup/original.xlsx',read_only=True)['All colleges'].iter_rows(min_row=2,max_col=11,values_only=True):
        d=R.get(r[0])
        x=T.get(r[0],{}); ok=good(d)
        if not ok and not(x.get('p') or x.get('e')): continue
        a=link.get(r[0],[]); used.update(x[0] for x in a); s=status(r[4],d); v=info(d) if ok else ['','','','','']; e0=len(v[1])+len(v[2])
        for q in dict.fromkeys(x.get('p',[])):
            if dg(q) not in {dg(l) for l in v[1].split('\n')}: v[1]=(v[1]+'\nOfficial: '+q).strip()
        for q in dict.fromkeys(y.lower() for y in x.get('e',[])):
            if q not in v[2].lower(): v[2]=(v[2]+'\nOfficial: '+q).strip()
        v[3]=v[3] or x.get('n','')
        for q in dict.fromkeys(str(p[8]).strip() for p in a if p[8]): # the AICTE file's own phone, when the website did not show it
            if dg(q) not in {dg(l) for l in v[1].split('\n')}: v[1]=(v[1]+'\nNot stated: '+q+' (from the AICTE file)').strip()
        if not ok: s='Contact found in the earlier autonomous college check'+(': '+x['src'] if x.get('src') else '')
        rows.append([r[1],r[2],r[3],'Both files' if a else 'India file','Yes' if r[0] in short else '','Yes' if r[0] in auto or 'Autonomous' in str(r[7]) else '',r[0],j(x[2] for x in a),j(x[7] for x in a),r[7],r[8],r[9],r[4],*v,'' if s=='OK' else s]); n['both' if a else 'india']+=1
    seen=set()
    for a in A:
        if a[0] in used: continue
        d=S.get(f'A-{a[0]}'); q=Q.get(str(a[0])); m=M.get(str(a[0])); code=m['code'] if m and m['level']=='sure' else q['code'] if q and q['level']=='sure' else ''
        if a[2] in seen: continue
        base=[a[3],a[1],a[5],'AICTE file','Yes' if code in short else '','Yes' if code in auto else '',code,a[2],a[7],'',a[6],'']
        if good(d): s=status(d['web'],d); rows.append([*base,d['web'],*info(d),'' if s=='OK' else s]); n['aicte']+=1; seen.add(a[2])
        elif a[8]: rows.append([*base,a[9] or '','','Not stated: '+str(a[8]),'','',a[4],'Phone is from the AICTE file (Google listing), not from the college website']); n['aicte, phone already in the file']+=1; seen.add(a[2])
    # entries typed by the user into the combined file: {AISHE code: {column number: value}}
    for c,e in (json.load(open('typed entries.json',encoding='utf8')) if os.path.exists('typed entries.json') else {}).items():
        for r in rows:
            if r[6]==c:
                for k,v in e.items():
                    if v.lower() not in str(r[int(k)-1] or '').lower(): r[int(k)-1]=(str(r[int(k)-1] or '')+'\n'+v).strip()
    rows.sort(key=lambda x:(str(x[1]).upper(),str(x[2]).upper(),str(x[0]).upper()))
    tmp='full/building_combined.xlsx'; X=xlsxwriter.Workbook(tmp,{'strings_to_formulas':False,'strings_to_urls':False,'constant_memory':True}); s=X.add_worksheet('All colleges'); F=lambda **k:X.add_format({'font_name':'Arial','font_size':10,'valign':'top','text_wrap':1,**k}); W=F(); hd=F(bold=1,bg_color='#1F3864',font_color='white'); gr=F(bold=1,bg_color='#2E7D32',font_color='white')
    for k,(h,w) in enumerate(H): s.set_column(k,k,w)
    s.set_row(0,32); s.freeze_panes(1,2); s.set_landscape()
    for k,(h,w) in enumerate(H): s.write_string(0,k,h,gr if 14<=k<=18 else hd)
    for i,r in enumerate(rows,1):
        s.set_row(i,75); s.write_number(i,0,i,W)
        for k,v in enumerate(r,1):
            if v not in(None,''): s.write_string(i,k,str(v)[:32700],W)
    s.autofilter(0,0,len(rows),len(H)-1); X.close(); os.replace(tmp,OUT); json.dump([os.stat(OUT).st_mtime_ns,os.stat(OUT).st_size],open('full/combined_written.json','w')); print(len(rows),'colleges',dict(n),'with courses',sum(bool(r[13]) for r in rows),'shortlisted',sum(r[4]=='Yes' for r in rows),'autonomous',sum(r[5]=='Yes' for r in rows)); return 0
if __name__=='__main__': sys.exit(main())
