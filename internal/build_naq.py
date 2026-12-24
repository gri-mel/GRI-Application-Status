#!/usr/bin/env python3
"""Question-level needs assessment data (exact English answers), checked against the analysis files.
A theme is kept for a CSO/cycle only when the mean of its question scores equals the theme score reported in the analysis file."""
import sys, re, json, argparse, collections, openpyxl
import re, openpyxl, collections
THEME_OF = {'organization governance':0,'org governance':0,'staff':1,'financial aspects':2,'financial aspect':2,'organization policies':3,'organization polices':3,'control system':4,'legal compliances':5,'program':6,'monitoring and evaluation':7,'m&e':7,'fundraising':8,'communication':9}
THEMES=['Governance','Staff and Culture','Finance','Policies','Control System','Legal Compliances','Program Systems','MEL','Fundraising','Communication']
def norm(s): return ' '.join(re.sub(r'[^a-z0-9 ]',' ',str(s or '').lower().replace('&',' and ')).split())
DEV=re.compile(r'[\u0900-\u097F]')
def english(t):
    if t is None: return ''
    out=[]
    for part in str(t).replace('\xa0',' ').split(';'):
        part=part.strip()
        if not part: continue
        segs=re.split(r'\s*/\s*',part)
        grp=[];cur=None
        for s in segs:
            k='h' if DEV.search(s) else 'e'
            if cur and cur[0]==k: cur[1].append(s)
            else:
                cur=[k,[s]];grp.append(cur)
        eng=[' / '.join(g[1]) for g in grp if g[0]=='e']
        out.append(' / '.join(eng) if eng else part)
    return '; '.join(' '.join(o.split()) for o in out)
def num(v):
    return float(v) if isinstance(v,(int,float)) and not isinstance(v,bool) else None
def read_rows(ws):
    return [list(r) for r in ws.iter_rows(values_only=True)]

PFX=['governance','organization s staff','finance','organization policies','control system','legal compliances','program systems','mel','fundraising','communication']
KEY=re.compile(r'vision|strategy|values|decision')
SECNAMES={'organization information','organization governance','org governance','legal compliances','organization polices','organization policies','financial aspects','financial aspect','control system','staff','program','monitoring and evaluation','m and e','fundraising','communication'}
def cleanq(t): return re.sub(r'^Please do the hindi of the following question\s*-\s*','',t).strip()
def expand(qs, headers):
    out=[]
    for t,i,q in qs:
        if q.endswith('...'):
            p=norm(q[:-3])
            for h in headers:
                if h and norm(h).startswith(p) and len(str(h))>len(q): q=str(h).strip(); break
        out.append((t,i,q))
    return out
def load(p): return openpyxl.load_workbook(p, read_only=True, data_only=True)
def ffill(row):
    out=[];last=None
    for s in row:
        if s: last=s
        out.append(last)
    return out
def analysis(wb, sheet):
    rows=read_rows(wb[sheet]); h=[str(x or '').strip() for x in rows[0]]
    d={norm(r[1]):r for r in rows[1:] if r[1]}
    d.update({'#'+str(r[0]).strip():r for r in rows[1:] if r[0]})
    return h, d
def acol(h, th, tag):
    for i,x in enumerate(h):
        n=norm(x)
        if n.endswith(norm(tag)) and 'stage' not in n and n.startswith(PFX[th]): return i
def themes_of(sec, hdr, lo, hi, oi_ok=True, avgcols=()):
    qs=[]
    for i in range(lo, min(hi, len(hdr))):
        q=hdr[i]
        if not q or i in avgcols: continue
        n=norm(sec[i]); t=THEME_OF.get(n)
        if n=='organization information' and oi_ok and KEY.search(norm(q)): t=1
        if t is None: continue
        if norm(q) in SECNAMES or 'avg' in norm(q): continue
        qs.append((t,i,str(q).strip()))
    return qs
def run_source(spec, wbs, A):
    """returns qlist [(theme,text)], per-code list of [score,answer] (None where theme not validated), stats"""
    pass
def build(args):
    out={}; stats=[]
    an14=load(args.xlsx14); an5=load(args.xlsx5) if args.xlsx5 else None
    def code_of(r): return str(r[0]).strip()
    # ---- generic emit
    def emit(cohort, label, qs, rows, ncol, tmap, A, h, tag, answer_fn, qcols_hdr, first, ccol=None):
        qlist=[[t, cleanq(english(q))] for t,i,q in qs]
        cso={}; ok=tot=0; names=0
        for r in rows:
            nm=r[ncol] if ncol<len(r) else None
            cc=('#'+str(r[ccol]).strip()) if ccol is not None and ccol<len(r) and r[ccol] else None
            key=cc if cc in A else (norm(nm) if nm and norm(nm) in A else None)
            if key is None: continue
            names+=1
            a=A[key]; code=str(a[0]).strip()
            ent=[None]*len(qs); 
            for th in range(10):
                idx=[k for k,(t,i,q) in enumerate(qs) if t==th]
                if not idx: continue
                vs=[num(r[qs[k][1]]) if qs[k][1]<len(r) else None for k in idx]
                nn=[v for v in vs if v is not None]
                c=acol(h,th,tag); e=num(a[c]) if c is not None else None
                good=bool(nn) and e is not None and abs(sum(nn)/len(nn)-e)<1e-6
                tot+=1; ok+=good
                for k,v in zip(idx,vs):
                    sc=(int(v) if v==int(v) else v) if (good and v is not None) else None
                    ent[k]=[sc,answer_fn(r,k,qs[k],int(v) if v is not None else 0)]
            cso[code]=ent
        stats.append((f'C{cohort} {label}', names, ok, tot, len(cso)))
        out.setdefault(str(cohort),{})[label]={'q':qlist,'c':cso}
    # ---- C3 2024 / 2025 (Avg score sheet + Response sheet for answers)
    def resp_fn(wb):
        rr=read_rows(wb['Response']); rh=[str(x or '').strip() for x in rr[0]]
        pos={}
        for j,x in enumerate(rh): pos.setdefault(norm(x),j)
        rn=next(i for i,x in enumerate(rh) if 'name of organi' in x.lower())
        byname={norm(r[rn]):r for r in rr[1:] if r[rn]}
        def fn(r,k,q,v, _n=[None]):
            return None
        return pos,byname,rn
    def make_answer_resp(pos,byname,nm_of_row):
        def fn(r,k,q,v):
            nm=norm(nm_of_row(r)); rw=byname.get(nm); j=pos.get(norm(q[2]))
            if rw is None or j is None or j>=len(rw) or rw[j] in (None,''): return None
            return english(rw[j])
        return fn
    # C3
    if args.c3_2024 and args.c3_2025:
        h,A=analysis(an14,'C3-Phase 1,2&3')
        for path,label,tag,sheet in [(args.c3_2024,'Baseline','2024','Avg'),(args.c3_2025,'Mid 1','2025','Avg')]:
            wb=load(path); rows=read_rows(wb[sheet]); sec=ffill(rows[0]); hdr=rows[1]
            ncol=next(i for i,x in enumerate(hdr) if 'name of organi' in str(x or '').lower())
            qs=themes_of(sec,hdr,3,len(hdr))
            pos,byname,rn=resp_fn(wb)
            qs=expand(qs,[x for x in read_rows(wb['Response'])[0]])
            fn=make_answer_resp(pos,byname,lambda r,_n=ncol:r[_n])
            emit(3,label,qs,rows[2:],ncol,None,A,h,tag,fn,None,2,ccol=1)
    # C4 2025 baseline
    if args.c4:
        h,A=analysis(an14,'C-4 Phase 1&2'); wb=load(args.c4)
        sm=read_rows(wb['Score-Mapped']); raw=read_rows(wb['Raw Data']); sec=ffill(sm[0]); hdr=sm[1]
        rawh=raw[0]; rawby={norm(r[1]):r for r in raw[1:] if r[1]}
        qs=themes_of(sec,hdr,1,len(hdr))
        def fn(r,k,q,v):
            rw=rawby.get(norm(r[1])); i=q[1]
            if rw is None or i>=len(rw) or rw[i] in (None,''): return None
            return english(rw[i])
        emit(4,'Baseline',qs,sm[9:],1,None,A,h,'2025',fn,None,9,ccol=0)
    # C5 2026 baseline: answers from the Responses sheet (matched by form ID); MEL scores exclude answers that picked option 5
    if args.c5:
        wb=load(args.c5); m=read_rows(wb['Master Score Sheet']); st=read_rows(wb['Stage']); rs=read_rows(wb['Responses'])
        A2={norm(r[2]):r for r in st[1:] if r[2]}
        rhe=[norm(english(x))[:50] for x in rs[0]]
        RB={str(r[0]).strip():r for r in rs[1:] if r[0]}
        sec=ffill(m[0]); hdr=m[1]
        TM=['governance','organization s staff','finance','organization policies','control system','legal compliances','program systems','monitoring','fundraising','communication']
        def th_of(s):
            n=norm(s)
            for k,x in enumerate(TM):
                if n.startswith(x): return k
        qs=[(th_of(sec[i]),i,str(hdr[i])) for i in range(3,len(hdr)) if th_of(sec[i]) is not None and re.match(r'\s*\d+\.',str(hdr[i] or ''))]
        def rcol(i):
            h=norm(english(re.sub(r'^\s*\d+\.','',str(hdr[i]))))[:50]
            return rhe.index(h) if h in rhe else None
        RC={i:rcol(i) for t,i,q in qs}
        def ans(r,i):
            rw=RB.get(str(r[0]).strip()); j=RC.get(i)
            if rw is None or j is None or j>=len(rw) or rw[j] in (None,''): return None
            return english(rw[j])
        def opt5(r,i):
            a=ans(r,i); o=m[6][i] if i<len(m[6]) else None
            return bool(a and o and norm(a)==norm(english(o)))
        qlist=[[t,cleanq(english(q))] for t,i,q in qs]; cso={}; ok=tot=names=0
        sc=[3,5,7,9,11,13,15,17,19,21]
        for r in m[8:]:
            if not r[2] or norm(r[2]) not in A2: continue
            names+=1; a=A2[norm(r[2])]; code=str(a[1]).strip(); ent=[None]*len(qs)
            for t in range(10):
                idx=[k for k,(tt,i,q) in enumerate(qs) if tt==t]
                if not idx: continue
                vs=[]
                for k in idx:
                    v=num(r[qs[k][1]])
                    if t==7 and opt5(r,qs[k][1]): v=None
                    vs.append(v)
                nn=[v for v in vs if v is not None]; e=num(a[sc[t]])
                good=bool(nn) and e is not None and abs(sum(nn)/len(nn)-e)<1e-6
                tot+=1; ok+=good
                for k,v in zip(idx,vs): ent[k]=[int(v) if (good and v is not None) else None, ans(r,qs[k][1])]
            cso[code]=ent
        stats.append(('C5 Baseline',names,ok,tot,len(cso)))
        out.setdefault('5',{})['Baseline']={'q':qlist,'c':cso}
    # Cohort 2: answers only (no question-level scores exist). Question -> theme from the question lists of the other cohorts.
    if args.c2_base or args.c2_end:
        h,A=analysis(an14,'C-2_Phase 1&2')
        TH={}
        for path,sheet in [(args.c3_2024,'Avg'),(args.c1,'Avg'),(args.c3_2025,'Avg')]:
            if not path: continue
            rows=read_rows(load(path)[sheet]); sec=ffill(rows[0])
            for i,(sx,q) in enumerate(zip(sec,rows[1])):
                t=THEME_OF.get(norm(sx))
                if norm(sx)=='organization information' and q and KEY.search(norm(q)): t=1
                if t is not None and q: TH.setdefault(norm(english(q))[:45],t)
        ALIAS={'purvanchal':'purvanchal rural','jan shaurya':'jan shourya'}
        def c2code(n):
            k=norm(n)
            for a_,b_ in ALIAS.items():
                if k.startswith(a_): k=b_
            cand=[x for x in A if not x.startswith('#') and (x==k or x.startswith(k+' ') or k.startswith(x+' ') or (len(k)>5 and (k in x or x in k)) or (k.startswith(b_) if False else False))]
            if not cand and k.startswith('purvanchal rural'): cand=[x for x in A if x.startswith('purvanchal')]
            if not cand and k.startswith('vikalp'): cand=[x for x in A if x.startswith('vikalp')]
            return str(A[cand[0]][0]).strip() if len(cand)==1 else None
        for path,label,hr,nc in [(args.c2_base,'Baseline',1,1),(args.c2_end,'Endline',0,0)]:
            if not path: continue
            rows=read_rows(load(path)['Sheet1']); hd=rows[hr]
            qs=[]
            for i,q in enumerate(hd):
                if not q: continue
                t=TH.get(norm(english(q))[:45])
                if t is None:
                    if str(q).startswith('As per the Memorandum'): t=0
                    else: continue
                qs.append((t,i,str(q).strip()))
            qs=expand(qs,[str(x) for x in hd])
            qlist=[[t,cleanq(english(q))] for t,i,q in qs]; cso={}; names=0
            for r in rows[hr+1:]:
                nm=r[nc]
                if not nm: continue
                name=str(nm)
                code=c2code('vikalp' if DEV.search(name) else name)
                if not code: continue
                names+=1
                cso[code]=[[None,(english(r[i]) if i<len(r) and r[i] not in (None,'') else None)] for t,i,q in qs]
            stats.append(('C2 '+label,names,0,0,len(cso)))
            out.setdefault('2',{})[label]={'q':qlist,'c':cso}
    # C1 Phase 2 (Endline)
    if args.c1:
        h,A=analysis(an14,'C-1 Phase 1&2'); wb=load(args.c1)
        m=read_rows(wb['Avg']); sec=ffill(m[0]); hdr=m[1]
        avgc=[i for i,x in enumerate(hdr) if norm(x) in SECNAMES]
        qs=themes_of(sec,hdr,3,len(hdr),avgcols=avgc)
        rr=read_rows(wb['Response']); rh=[str(x or '').strip() for x in rr[0]]
        qs=expand(qs,rh)
        pos={}
        for j,x in enumerate(rh): pos.setdefault(norm(x),j)
        byname={norm(r[0]):r for r in rr[1:] if r[0]}
        def fn(r,k,q,v):
            rw=byname.get(norm(r[2])); j=pos.get(norm(q[2]))
            if rw is None or j is None or j>=len(rw) or rw[j] in (None,''): return None
            return english(rw[j])
        emit(1,'Endline',qs,m[2:],2,None,A,h,'Phase-2',fn,None,2)
    return out, stats
if __name__=='__main__':
    ap=argparse.ArgumentParser()
    for k in ['xlsx14','xlsx5','c1','c2_base','c2_end','c3_2024','c3_2025','c4','c5','out','test','pass_env']: ap.add_argument('--'+k.replace('_','-'),dest=k)
    a=ap.parse_args(); a.c3_2024=getattr(a,'c3_2024',None)
    args=a
    out,stats=build(args)
    for s in stats: print('%-14s CSOs %d | theme checks passed %d of %d | CSOs with answers %d'%s)
    tot={c:sum(len(v['c']) for v in d.values()) for c,d in out.items()}
    import os, datetime
    D={'updated':datetime.datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC'),'cohorts':out}
    if args.test: json.dump(D,open(args.test,'w'),ensure_ascii=False,separators=(',',':'))
    if args.out:
        pw=os.environ.get(args.pass_env or 'INTERNAL_PASS','')
        if not pw: raise SystemExit('Passphrase env var not set')
        sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
        from build_internal import enc_obj
        json.dump(enc_obj(D,pw),open(args.out,'w'))
