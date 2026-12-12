import csv,re,collections,glob,json,os
from pptx.dml.color import RGBColor
RDIR=(glob.glob('/mnt/user-data/uploads/Kohat Div Dashboard/Campaign Coverages/')+[''])[0]
def _n(x):
    try: return float(x)
    except: return 0.0
_norm=lambda s:re.sub(r'[^A-Z0-9]','',(s or '').upper())
def load_cov(DATA):
    out={}
    for rnd,f in (('SNID Sep 2026','SNID Sep 2026'),('SNID Nov 2026','SNID Nov 2026'),('NID Dec 2026','NID Dec 2026')):
        cr=[x for x in csv.DictReader(open(RDIR+f'Export_tbl_controlroom {f}.csv',encoding='utf-8-sig')) if x['Cday']=='1' and x['District'] in('HANGU','KARAK','KOHAT','KURRAM','ORAKZAI')]
        U={x['k']:x for x in DATA['uc'] if x['r']==rnd}
        for x in cr:
            k=x['District']+'|'+_norm(x['UC'])
            if k not in U: continue
            u=U[k]; tgt=u['tg']/3
            if not tgt: continue
            sd=_n(x['CovNA059'])+_n(x['CovRef059']); rec=_n(x['RecNA059'])+_n(x['RecRef059'])
            out.setdefault(rnd,{})[k]=dict(d=u['d'],t=u['t'],u=u['u'],cov=100*(_n(x['HH059'])+sd)/tgt,sdm=(100*sd/rec if rec else None))
    return out
def part1(d,prs,tmpl,E,DATA,cov=[None]):
    from ermbuild import new_slide,add_table,tb,RED,GREEN,NAVY,CAMP
    if cov[0] is None: cov[0]=load_cov(DATA)
    C=cov[0]; dn=d.title()
    SEP,NOV,DEC=C['SNID Sep 2026'],C['SNID Nov 2026'],C['NID Dec 2026']
    nrep=sum(1 for k in DEC if k.startswith(d+'|')); ntot=sum(1 for k in NOV if k.startswith(d+'|'))
    note=f'NID Dec: {nrep} of {ntot} UCs have reported Day-1 coverage so far; the rest show –.' if nrep else 'NID Dec Day-1 coverage: no UC of this district has reported yet.'
    keys=sorted({k for k in list(SEP)+list(NOV) if k.startswith(d+'|')},key=lambda k:(NOV.get(k) or SEP.get(k))['u'])
    info=lambda k:(NOV.get(k) or SEP.get(k))
    slides=[]
    def uc_slides(title,sub,fld,thr,fmt):
        rows=sorted(keys,key=lambda k:(NOV[k][fld] if k in NOV and NOV[k][fld] is not None else 999))
        pages=[rows[i:i+13] for i in range(0,len(rows),13)]
        for pi,pg in enumerate(pages,1):
            sl=new_slide(prs,tmpl,title+(f' ({pi}/{len(pages)})' if len(pages)>1 else '')+' · Day-1',sub,'PART 1 · COVERAGES',d,0)
            def v(r,k):
                x=r.get(k); return fmt(x[fld]) if x and x[fld] is not None else '–'
            body=[[info(k)['t'],info(k)['u'],v(SEP,k),v(NOV,k),v(DEC,k)] for k in pg]
            def cf(i,j,val):
                if j in(2,3,4):
                    k=pg[i]; r=SEP if j==2 else NOV if j==3 else DEC; x=r.get(k)
                    if x and x[fld] is not None: return {'color':GREEN if x[fld]>=thr else RED,'bold':True}
            add_table(sl,['Tehsil','UC','SNID Sep','SNID Nov','NID Dec'],body,[2500000,3300000,1700000,1700000,1700000],sz=11,rowh=300000,cellfn=cf)
            tb(sl,457200,6000000,11000000,300000,'Green meets the benchmark, red does not. '+note,10,False,'5F6B7A')
            slides.append(sl)
    def share(title,sub,fld,thr):
        teh=sorted({info(k)['t'] for k in keys})
        def stat(R,t=None):
            ks=[k for k in keys if k in R and R[k][fld] is not None and (t is None or info(k)['t']==t)]
            return len(ks),sum(1 for k in ks if R[k][fld]<thr)
        rows=[]
        for t in teh+[None]:
            a,b=stat(SEP,t);c,e=stat(NOV,t);g,h=stat(DEC,t)
            rows.append([t or 'District total',a,b,f'{100*b/a:.0f}%' if a else '–',c,e,f'{100*e/c:.0f}%' if c else '–',f'{h} of {g}' if g else '–',f'{100*h/g:.0f}%' if g else '–'])
        sl=new_slide(prs,tmpl,title+' · Day-1',sub,'PART 1 · COVERAGES',d,0)
        add_table(sl,['Tehsil','UCs (Sep)','Below Sep','% Sep','UCs (Nov)','Below Nov','% Nov','Below Dec (of reported)','% Dec'],rows,[2300000,1100000,1100000,1000000,1100000,1100000,1000000,1100000,1000000],sz=11,rowh=330000,cellfn=lambda i,j,v:{'bold':True} if i==len(rows)-1 else None)
        tb(sl,457200,4600000,11000000,300000,note,10,False,'5F6B7A')
        slides.append(sl)
    f1=lambda x:f'{x:.1f}%'
    uc_slides('HH coverage by UC','Day-1 total household coverage by UC, SNID Sep and SNID Nov compared. Benchmark 95%','cov',95,f1)
    share('Share of UCs below 95% HH coverage','Day-1 · by tehsil','cov',95)
    uc_slides('Same-day missed coverage by UC','Day-1 share of recorded missed children covered the same day. Benchmark 40%','sdm',40,f1)
    share('Share of UCs below 40% same-day coverage','Day-1 · by tehsil','sdm',40)
    return slides

def dec_summary(d,DATA):
    f=RDIR+'Export_tbl_controlroom NID Dec 2026.csv'
    prof={x['k']:x for x in DATA['prof'] if x['r']=='NID Dec 2026'}
    rr=[x for x in csv.DictReader(open(f,encoding='utf-8-sig')) if x['District']==d and x['Cday']=='1' and x['District']+'|'+_norm(x['UC']) in prof]
    if not rr: return None
    g=lambda c:sum(_n(x[c]) for x in rr)
    tg=sum(prof[x['District']+'|'+_norm(x['UC'])]['hh'] for x in rr)/3
    hh=g('HH059');sd=g('CovNA059')+g('CovRef059');rec=g('RecNA059')+g('RecRef059')
    sna=g('RecNA059')-g('CovNA059');sref=g('RecRef059')-g('CovRef059')
    ntot=sum(1 for k in prof if k.startswith(d+'|'))
    return dict(n=len(rr),ntot=ntot,tg=tg,hh=hh,sd=sd,tot=hh+sd,pct=100*(hh+sd)/tg,mmp=g('CovMob'),guests=g('Guests'),school=g('VaccinatedSchool'),streets=g('OutofH059'),transit=g('Transit059'),fixed=g('FixSite059'),
       recna=g('RecNA059'),recref=g('RecRef059'),rec=rec,covna=g('CovNA059'),covref=g('CovRef059'),sdpct=100*sd/rec if rec else 0,sna=sna,sref=sref,still=sna+sref,stillrec=100*(sna+sref)/rec if rec else 0,stilltg=100*(sna+sref)/tg,zero=g('ZeroRt'))
