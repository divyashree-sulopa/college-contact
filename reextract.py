"""Re-make data*.jsonl from the saved pages without visiting any website. Do not run while collection is going on.
Usage: python reextract.py OUTDIR"""
import sys,os,json,gzip,glob
from concurrent.futures import ProcessPoolExecutor
from collect_full import extract
KEEP=('code','name','state','dist','web','short','shared','browser')
def one(f):
    rows={}
    for l in open(f,'rb'):
        try: d=json.loads(l); rows.setdefault(d['web'],{})[d['code']]=d
        except ValueError: pass
    b=os.path.basename(f); t=f+'.new'; dump=lambda d: json.dumps(d,ensure_ascii=False)+'\n'
    with open(t,'w',encoding='utf8') as o:
        try:
            with gzip.open(os.path.join(os.path.dirname(f),b.replace('data','pages',1)+'.gz'),'rt',encoding='utf8',errors='ignore') as z:
                for l in z:
                    p=json.loads(l)
                    if not p['pages']: continue
                    for d in rows.pop(p['web'],{}).values():
                        try: d=extract({**{k:d[k] for k in KEEP if k in d},'err':p['err'],'pages':p['pages']})
                        except Exception: pass
                        o.write(dump(d))
        except (OSError,EOFError,ValueError): pass # damaged tail after an interruption: the rest keep their first result
        for v in rows.values():
            for d in v.values(): o.write(dump(d))
    os.replace(t,f); return b
if __name__=='__main__':
    with ProcessPoolExecutor(3) as ex: print(list(ex.map(one,glob.glob(os.path.join(sys.argv[1],'data*.jsonl')))))
