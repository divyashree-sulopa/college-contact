"""Add the collected data to the input workbook itself. Usage: python update_input.py WORKBOOK OUTDIR
Keeps every existing tab, column and typed note. If the file was saved by someone since the last update, a copy goes to backup first."""
import sys,os,json,glob,time,shutil,sqlite3,openpyxl,xlsxwriter
def merge(a,b):
    """Combine what the stages found, so a later stage never loses an earlier find."""
    if not a or a['err'] or 'emails' not in a: return b if not a or not b['err'] else a
    if b['err'] or 'emails' not in b or b.get('spam'): return a
    if a.get('spam'): return b
    o=dict(b if b['chars']>=a['chars'] else a); p=a if o['chars']==b['chars'] else b
    for k in('phones','emails'):
        g=lambda v: ''.join(c for c in v if c.isdigit())[-10:] if k=='phones' else v
        x={g(i['v']):i for i in p[k]}
        for i in o[k]:
            if i['role'] or g(i['v']) not in x: x[g(i['v'])]=i
        o[k]=sorted(x.values(),key=lambda i:not i['role'])
    for k in('courses','depts','srcs'): o[k]=list(dict.fromkeys(a.get(k,[])+b.get(k,[])))
    for k in('principal','address'): o[k]=a.get(k) or b.get(k) or ''
    if a.get('name_on_site') or b.get('name_on_site'): o['name_on_site']=True
    return o
def freebies(od):
    """Results from websites found by free_steps.py; only ones that opened, so an old remark is never replaced by a failure."""
    for f in sorted(glob.glob(os.path.join(od,'data*.jsonl'))):
        for l in open(f,'rb'):
            try: d=json.loads(l)
            except ValueError: continue
            if not d['err'] and not d.get('spam'): d['found']=1; yield d
def cut(xs):
    o='\n'.join(xs)
    return o if len(o)<=32000 else o[:32000].rsplit('\n',1)[0]+'\n(more on website)'
def item(x): return (x['role'] or 'Not stated')+(f" ({x['name']})" if x['name'] and x['role'] else '')+': '+x['v']
def status(web,d):
    if not web and not d: return 'No website in AISHE list'
    if not d: return 'Not visited yet'
    if d['err']: return 'Website could not be read: '+d['err']
    if d.get('spam'): return 'Website looks like an unrelated or spam page; details left out'
    n=['Website found by search: '+d['web']] if d.get('found') else []
    if not(d['emails'] or d['phones']): n.append('No email or phone readable')
    if d['name_on_site'] is False: n.append('CHECK: college name not found on this website')
    if d['shared']>1: n.append(f"Website shared by {d['shared']} colleges")
    if d['hidden_emails']: n.append('Some emails are hidden from scripts; see website')
    return '; '.join(n) or 'OK'

NEW=[('Courses offered',50),('Phone numbers (whose)',46),('Emails (whose)',46),('Principal (from website)',28),('Postal address',45),('Departments / subjects',34),('In shortlist',11),('Result',44),('Pages read',45)]
SHORTNEW=('Courses offered','Phone numbers (whose)','Emails (whose)','Result'); NN={n for n,_ in NEW}
WID={'AISHE code':11,'College name':55,'State':20,'District':20,'Website':34,'Year established':12,'Location':10,'College type':24,'Management':28,'Affiliated university':42,'University type':24,'Likely type (from name)':24,'Principal':30,'Official email':34,'Phone':32,'Source page':42,'Principal / contact name':28,'Status / notes':28}
OW={'College name':50,'State':18,'District':18,'Website':32,'Year established':11,'Location':9,'College type':22,'Management':26,'Affiliated university':36,'University type':22,'Likely type (from name)':22}
YEL={'Principal / contact name','Official email','Phone','Status / notes'}
def stamp(p): s=os.stat(p); return [s.st_mtime_ns,s.st_size]
def backup_workbook(book,od,force=False):
    """Use the collection workflow's backup convention before replacing a workbook."""
    current=stamp(book); mark=os.path.join(od,'last_written.json')
    if os.path.exists(mark):
        with open(mark) as f: previous=json.load(f)
    else: previous=None
    if force or previous!=current:
        folder=os.path.join(os.path.dirname(os.path.abspath(book)),'backup'); os.makedirs(folder,exist_ok=True)
        name='your version '+time.strftime('%d %b %H%M%S')+'.xlsx'
        target=os.path.join(folder,name); suffix=1
        while os.path.exists(target):
            target=os.path.join(folder,name[:-5]+f' {suffix}.xlsx'); suffix+=1
        shutil.copy2(book,target)
    return current
def append_lines(current,additions):
    text=str(current or '')
    known=set(text.splitlines()); new=[]
    for line in additions:
        if line and line not in known:
            new.append(line); known.add(line)
    if not new: return current
    return text+('\n' if text and not text.endswith('\n') else '')+'\n'.join(new)
def preserve_existing(generated,previous):
    for name in ('Phone numbers (whose)','Emails (whose)','Result','Pages read'):
        generated[name]=append_lines(generated.get(name),str(previous.get(name) or '').splitlines())
    return generated
def recovery_annotations(current,contacts,attempts,pending=False):
    """Overlay resumable recovery candidates and source/status details on workbook fields."""
    result=dict(current)
    if not contacts and not attempts and not pending: return result
    email_values={v for k,v,*_ in contacts if k=='email'}
    phone_values={v for k,v,*_ in contacts if k=='phone'}
    phone_lines=[]; email_lines=[]; source_lines=[]
    for kind,value,source,stage,review in contacts:
        clean=lambda v:' '.join(str(v or '').split())
        line=f"Candidate (unverified): {clean(value)} | source: {clean(source)} | stage: {clean(stage)} | review: {clean(review)}"
        (email_lines if kind=='email' else phone_lines).append(line)
        source_lines.append(f"Recovery candidate source ({clean(stage)}): {clean(source)}")
    details=[f'{stage}={status}'+(f' ({detail})' if detail else '') for stage,status,detail in attempts]
    if contacts:
        note=(f"Recovery integration: candidates are unverified "
              f"({len(email_values)} email, {len(phone_values)} phone); "
              f"attempts: {'; '.join(details) if details else 'none'}")
    else:
        note=f"Recovery integration: unresolved; attempts: {'; '.join(details) if details else 'none'}"
    result['Phone numbers (whose)']=append_lines(result.get('Phone numbers (whose)'),phone_lines)
    result['Emails (whose)']=append_lines(result.get('Emails (whose)'),email_lines)
    result['Pages read']=append_lines(result.get('Pages read'),dict.fromkeys(source_lines))
    # Replace only our prior generated note; leave any other result text untouched.
    old=str(result.get('Result') or '')
    retained=[line for line in old.splitlines() if not line.startswith('Recovery integration:')]
    result['Result']=append_lines('\n'.join(retained),[note])
    return result
def load_recovery_data(recovery_db):
    recovered={}
    if not os.path.exists(recovery_db): return recovered
    db=sqlite3.connect(recovery_db)
    try:
        for c,k,v,src,stage,review in db.execute('SELECT code,kind,value,source,stage,review FROM contact ORDER BY code,kind,value,source'):
            recovered.setdefault(str(c).strip().upper(),[[],[]])[0].append((k,v,src,stage,review))
        for c,stage,status,detail in db.execute('SELECT code,stage,status,detail FROM attempt ORDER BY code,stage'):
            recovered.setdefault(str(c).strip().upper(),[[],[]])[1].append((stage,status,detail))
    finally: db.close()
    return recovered
def main(book,od):
    if os.name=='nt':
        import ctypes; k=ctypes.windll.kernel32; k.GetCurrentProcess.restype=ctypes.c_void_p; k.SetPriorityClass(ctypes.c_void_p(k.GetCurrentProcess()),0x20)
    try: os.rename(book,book)
    except PermissionError: print('OPEN: close the workbook in Excel so it can be updated'); return 3
    mark=os.path.join(od,'last_written.json'); st0=backup_workbook(book,od)
    R={}
    for f in sorted(glob.glob(os.path.join(od,'data*.jsonl'))):
        for l in open(f,'rb'):
            try: d=json.loads(l); R[d['code']]=merge(R.get(d['code']),d)
            except ValueError: pass
    for d in freebies(os.path.join(os.path.dirname(os.path.abspath(__file__)),'free')): R[d['code']]=merge(R.get(d['code']),d)
    recovery_db=os.path.join(os.path.dirname(os.path.abspath(__file__)),'recovery','recovery.sqlite3')
    recovered=load_recovery_data(recovery_db)
    src=openpyxl.load_workbook(book,read_only=True); vals=openpyxl.load_workbook(book,read_only=True,data_only=True)
    short={r[0] for r in vals['Shortlist'].iter_rows(min_row=2,values_only=True)}
    header=[str(x or '') for x in next(vals['All colleges'].iter_rows(min_row=1,max_row=1,values_only=True))]
    old_fields=('Phone numbers (whose)','Emails (whose)','Result','Pages read')
    old_index={name:header.index(name) for name in old_fields if name in header}
    previous={}
    for r in vals['All colleges'].iter_rows(min_row=2,values_only=True):
        if r and r[0]:
            previous.setdefault(str(r[0]).strip().upper(),{name:r[index] for name,index in old_index.items()})
    tmp=os.path.join(od,'building_input.xlsx'); X=xlsxwriter.Workbook(tmp,{'strings_to_formulas':False,'strings_to_urls':False,'constant_memory':True})
    F=lambda **k: X.add_format({'font_name':'Arial','font_size':10,'valign':'top',**k})
    P=F(); W=F(text_wrap=1); L=F(font_color='#0563C1',underline=1); Y=F(bg_color='#FFF9DB'); T=F(bold=1,font_size=14); BT=F(bold=1); N=F(num_format='#,##0'); BN=F(bold=1,top=1,num_format='#,##0')
    H=F(bold=1,bg_color='#1F3864',font_color='white',text_wrap=1); G=F(bold=1,bg_color='#2E7D32',font_color='white',text_wrap=1); cnt=0
    first={}; pending=any(r[4] and r[0] not in R for r in vals['All colleges'].iter_rows(min_row=2,values_only=True))
    for i,r in enumerate(vals['All colleges'].iter_rows(min_row=2,max_col=3,values_only=True),2): first.setdefault(r[2],i)
    def put(s,i,j,v,f):
        if v is None or v=='': return
        if isinstance(v,(int,float)) and not isinstance(v,bool): s.write_number(i,j,v,f)
        else: s.write_string(i,j,str(v)[:32700],f)
    def cells(r,d):
        g=d if d and not d['err'] and not d.get('spam') else {}
        out={'Courses offered':cut(g.get('courses',[])),'Phone numbers (whose)':cut([item(x) for x in g.get('phones',[])]),'Emails (whose)':cut([item(x) for x in g.get('emails',[])]),'Principal (from website)':g.get('principal',''),'Postal address':g.get('address',''),'Departments / subjects':cut(g.get('depts',[])),'In shortlist':'Yes' if r[0] in short else '','Pages read':cut(g.get('srcs',[]))}
        out=recovery_annotations(out,*recovered.get(str(r[0]).strip().upper(),([],[])))
        return preserve_existing(out,previous.get(str(r[0]).strip().upper(),{}))
    order=['All colleges']+[n for n in src.sheetnames if n!='All colleges']
    for name in order:
        s=X.add_worksheet(name); it=src[name].iter_rows(values_only=True)
        if name in('All colleges','Shortlist','Autonomous contacts'):
            h=list(next(it)); keep=[j for j,x in enumerate(h) if x is not None and not (x in NN if name=='All colleges' else x in SHORTNEW if name=='Shortlist' else False)]; add=[(n,w) for n,w in NEW if name=='All colleges' or name=='Shortlist' and n in SHORTNEW]
            hs=[h[j] for j in keep]; web=hs.index('Website')
            for k,x in enumerate(hs): s.set_column(k,k,(OW if name=='All colleges' else WID).get(x,WID.get(x,20)),Y if x in YEL and name=='Shortlist' or x=='Status / notes' else None)
            for k,(n,w) in enumerate(add,len(hs)): s.set_column(k,k,w)
            s.freeze_panes(1,2); s.set_row(0,32)
            for k,x in enumerate(hs): s.write_string(0,k,str(x),H)
            for k,(n,w) in enumerate(add,len(hs)): s.write_string(0,k,n,G)
            i=0; hid=0
            for r in it:
                if all(v is None for v in r): continue
                i+=1; r=[r[j] if j<len(r) else None for j in keep]; d=R.get(r[0]) if add else None
                if add:
                    c=cells(r,d); c['Result']=status(r[web],d); got=bool(c['Phone numbers (whose)'] or c['Emails (whose)'] or c['Courses offered'])
                    wait=name=='All colleges' and pending and c['Result'] in('Not visited yet','No website in AISHE list'); hid+=wait
                    s.set_row(i,75 if got else 15,None,{'hidden':True} if wait else {})
                for k,v in enumerate(r):
                    if v is None: continue
                    x=hs[k]
                    if name!='All colleges' and x in('Website','Source page') and str(v).startswith('http') and len(str(v))<2000: s.write_url(i,k,str(v),L,str(v))
                    else: put(s,i,k,v,Y if name=='Shortlist' and x in YEL or x=='Status / notes' else W if x=='College name' else P)
                for k,(n,w) in enumerate(add,len(hs)): put(s,i,k,c[n],W)
            s.autofilter(0,0,i,len(hs)+len(add)-1)
            if hid: s.filter_column(len(hs)+[n for n,_ in add].index('Result'),'x != "Not visited yet" and x != "No website in AISHE list"')
            if name=='All colleges': s.activate(); s.set_first_sheet()
            if 'Status / notes' in hs: k=hs.index('Status / notes'); s.data_validation(1,k,i,k,{'validate':'list','source':['To contact','Emailed','Called','Demo booked','Not interested'],'error_type':'information'})
            if name=='All colleges': cnt=i
            s.set_landscape()
        elif name=='State summary':
            s.set_column(0,0,44); s.set_column(1,8,14); s.freeze_panes(3,1); s.set_landscape(); s.fit_to_pages(1,0)
            for i,(r,v) in enumerate(zip(it,vals[name].iter_rows(values_only=True))):
                tot=r and r[0]=='India total'
                for j,x in enumerate(r):
                    if x is None: continue
                    if isinstance(x,str) and x.startswith('='): s.write_formula(i,j,x.replace('_xlfn.COUNTIFS','COUNTIFS'),BN if tot else N,v[j] if v[j] is not None else 0)
                    elif j==0 and x in first and i>2: s.write_url(i,0,f"internal:'All colleges'!A{first[x]}",L,str(x))
                    else: put(s,i,j,x,T if i==0 else H if i==2 else BT if tot else P)
        else:
            s.set_column(0,0,24 if name=='Read me' else 20); s.set_column(1,1,95 if name=='Read me' else 20); i=-1; have=False
            for i,r in enumerate(it):
                have|=bool(r and r[0]=='Green columns')
                for j,x in enumerate(r): put(s,i,j,x,T if i==0 else BT if j==0 else W)
            if name=='Read me':
                s.hide_gridlines(2)
                if not have:
                    for a,b in(('Green columns','Read from each college\'s own website. Labels such as Principal, Admissions or Placement / TPO come from the words beside the contact. "Not stated" means the website did not say whose it is.'),('Result','"Not visited yet" rows are still to be collected. Rows marked CHECK may point to a website that is not the college\'s. Contacts shown only in images or PDFs cannot be read.')):
                        i+=1; s.write_string(i,0,a,BT); s.write_string(i,1,b,W)
    X.close(); src.close(); vals.close()
    if stamp(book)!=st0: print('CHANGED: the workbook was saved while updating, will redo'); return 4
    for _ in range(40): # wait up to 2 minutes if something is reading the file
        try: os.replace(tmp,book); break
        except PermissionError: time.sleep(3)
    else: print('OPEN: close the workbook in Excel so it can be updated'); return 3
    json.dump(stamp(book),open(mark,'w')); print(f'{len(R)} of {cnt} colleges visited'); return 0
if __name__=='__main__': sys.exit(main(*sys.argv[1:3]))
