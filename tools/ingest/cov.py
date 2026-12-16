DALL=lambda k,d:d=='ALL' or k.startswith(d+'|')
import csv,re,collections,glob,json,os
from pptx.dml.color import RGBColor
RDIR=(glob.glob('/mnt/user-data/uploads/Kohat Div Dashboard/Campaign Coverages/')+[''])[0]
def _n(x):
    try: return float(x)
    except: return 0.0
_norm=lambda s:re.sub(r'[^A-Z0-9]','',(s or '').upper())

def _cu(rnd='NID Dec 2026'):
    """catch-up day coverage of NID Dec (Export_tbl_catchup): {UC key: (covered NA, covered refusals)}, used only when Day-4 is selected"""
    import ermbuild as _e
    out={}
    if '4' not in _e.DSET: return out
    try:
        rows=[x for x in csv.DictReader(open(RDIR+f'Export_tbl_catchup {rnd}.csv',encoding='utf-8-sig')) if x.get('District') and x.get('UC')]
    except Exception: return out
    last={}
    for x in rows:
        k=(x['District']+'|'+_norm(x['UC']),x['Cday'])
        if k not in last or x['TimeStamp']>=last[k]['TimeStamp']: last[k]=x
    for (k,_),x in last.items():
        a=out.setdefault(k,[0.,0.]); a[0]+=_n(x['CCovNA059']); a[1]+=_n(x['CCovRef059'])
    return out
def _ac(rnd):
    """after-catch-up coverage {UC key: [covered NA, covered refusals]} (Export_tbl_aftercatchup), used only when Day-4 is selected"""
    import ermbuild as _e
    out={}
    if '4' not in _e.DSET: return out
    try: rows=[x for x in csv.DictReader(open(RDIR+f'Export_tbl_aftercatchup {rnd}.csv',encoding='utf-8-sig')) if x.get('District') and x.get('UC')]
    except Exception: return out
    last={}
    for x in rows:
        k=(x['District']+'|'+_norm(x['UC']),x.get('cday') or x.get('Cday'))
        if k not in last or x['TimeStamp']>=last[k]['TimeStamp']: last[k]=x
    for (k,_),x in last.items():
        a=out.setdefault(k,[0.,0.]); a[0]+=_n(x['ACCovNA059']); a[1]+=_n(x['ACCovRef059'])
    return out
def _lo(DATA,rnd):
    """leftover-area children {UC key: (recorded, covered)}, used only when Day-4 is selected"""
    import ermbuild as _e
    if '4' not in _e.DSET: return {}
    return {u['k']:(u.get('lor') or 0,u.get('loc') or 0) for u in DATA['uc'] if u['r']==rnd and (u.get('lor') or 0)}

def load_cov(DATA):
    out={}
    for rnd,f in (('SNID Sep 2026','SNID Sep 2026'),('SNID Nov 2026','SNID Nov 2026'),('NID Dec 2026','NID Dec 2026')):
        cr=[x for x in csv.DictReader(open(RDIR+f'Export_tbl_controlroom {f}.csv',encoding='utf-8-sig')) if x['Cday'] in __import__('ermbuild').DSET and x['District'] in('HANGU','KARAK','KOHAT','KURRAM','ORAKZAI')]
        U={x['k']:x for x in DATA['uc'] if x['r']==rnd}
        A={}
        for x in cr:
            k=x['District']+'|'+_norm(x['UC'])
            if k not in U: continue
            u=U[k]
            if not u['tg']: continue
            a=A.setdefault(k,dict(u=u,days=0,hh=0.,covna=0.,covref=0.,recna=0.,recref=0.))
            a['days']+=1;a['hh']+=_n(x['HH059']);a['covna']+=_n(x['CovNA059']);a['covref']+=_n(x['CovRef059']);a['recna']+=_n(x['RecNA059']);a['recref']+=_n(x['RecRef059'])
        for a_ in A.values(): a_['sd0']=a_['covna']+a_['covref']; a_['rec0']=a_['recna']+a_['recref']
        if True:
            for k,(cn_,cf_) in _cu(rnd).items():
                if k in A: A[k]['covna']+=cn_; A[k]['covref']+=cf_
            for k,(cn_,cf_) in _ac(rnd).items():
                if k in A: A[k]['covna']+=cn_; A[k]['covref']+=cf_
            for k,(lr_,lc_) in _lo(DATA,rnd).items():
                if k in A: A[k]['recna']+=lr_; A[k]['covna']+=lc_
        for k,a in A.items():
            u=a['u']; tgt=u['tg']/3*a['days']; sd=a['covna']+a['covref']; rec=a['recna']+a['recref']
            out.setdefault(rnd,{})[k]=dict(d=u['d'],t=u['t'],u=u['u'],cov=100*(a['hh']+sd)/tgt,sdm=(100*a['sd0']/a['rec0'] if a['rec0'] else None),recna=a['recna'],recref=a['recref'],covna=a['covna'],covref=a['covref'],tg=tgt,hh=a['hh'],sd=sd,rec=rec)
    return out
def part1(d,prs,tmpl,E,DATA,slide4=None,cov=[None]):
    import math
    from ermbuild import new_slide,add_table,tb,CAMP
    import charts as C_
    from charts import hbar,multi,box,chunks
    if cov[0] is None: cov[0]=load_cov(DATA)
    C=cov[0]; dn='Kohat Division' if d=='ALL' else d.title()
    SEP,NOV,DEC=C['SNID Sep 2026'],C['SNID Nov 2026'],C['NID Dec 2026']
    nrep=sum(1 for k in DEC if DALL(k,d)); ntot=len({(x.get('u') or x.get('n')) for x in DATA['uc'] if x.get('r')=='NID Dec 2026' and (d=='ALL' or str(x.get('d','')).upper()==d.upper())}) or sum(1 for k in NOV if DALL(k,d))
    note=f'NID Dec: {nrep} of {ntot} UCs have reported Day-1 coverage so far; only those UCs are shown.' if nrep else 'NID Dec Day-1 coverage: no UC of this district has reported yet.'
    keys=sorted({k for k in list(SEP)+list(NOV)+list(DEC) if DALL(k,d)})
    info=lambda k:(DEC.get(k) or NOV.get(k) or SEP.get(k))
    PART='PART 1 · COVERAGES'
    slides=[]
    def sub_note(sl,text,y=6230000):
        tb(sl,457200,y,11200000,300000,text,11,False,'5F6B7A')
    # ---------- 1. what happened to missed children ----------
    def num(t):
        try: return float(t.replace(',','').replace('%','').strip())
        except: return None
    rows={}
    if slide4 is not None:
        for sh in slide4.shapes:
            if sh.has_table:
                for r in list(sh.table.rows)[1:]:
                    rows[r.cells[1].text.strip()]=[num(r.cells[j].text) for j in (2,3,4)]
    rec=rows.get('Total recorded missed',[None]*3); cvd=rows.get('Total covered missed',[None]*3); stl=rows.get('Still Missed Including Leftover') or rows.get('Total still missed',[None]*3)
    sl=new_slide(prs,tmpl,'What happened to the missed children · Day-1','Recorded missed children: covered the same day vs still missed · SNID Sep, SNID Nov and NID Dec','PART 1 · COVERAGES',d,0)
    camps=['SNID Sep','SNID Nov','NID Dec' if nrep or True else 'NID Dec']
    _E=__import__('ermbuild'); inc=['sep' in _E.CSEL,'nov' in _E.CSEL,True]
    ok=[i for i in range(3) if rec[i] and inc[i]]
    cats=[camps[i]+('*' if i==2 else '') for i in ok]
    pc=[100*cvd[i]/rec[i] for i in ok]; ps=[100*stl[i]/rec[i] for i in ok]
    if 2 in ok:
        msg=f'NID Dec Day-1: {rec[2]:,.0f} missed children recorded · {cvd[2]:,.0f} ({pc[-1]:.1f}%) covered the same day · {stl[2]:,.0f} ({ps[-1]:.1f}%) still missed'
        good=pc[-1]>=40
    else:
        msg='NID Dec Day-1: no UC of this district has reported coverage yet, so only SNID Sep and SNID Nov are shown.'; good=False
    box(sl,457200,1130000,11270000,430000,msg,'D5F0DD' if good else 'F8D7D3',C_.GREEN if good else C_.RED,15)
    tb(sl,457200,1640000,5400000,300000,'Number of children',14,True,C_.NAVY)
    tb(sl,6200000,1640000,5500000,300000,'Share of recorded missed children (%)',14,True,C_.NAVY)
    multi(sl,457200,1950000,5500000,4200000,cats,[('Recorded missed',[rec[i] for i in ok]),('Covered same day',[cvd[i] for i in ok]),('Still missed',[stl[i] for i in ok])],[C_.NAVY,C_.GREEN,C_.RED],kind='col',fmt='#,##0',fs=12,gap=70)
    multi(sl,6200000,1950000,5500000,4200000,cats,[('Covered the same day',pc),('Still missed',ps)],[C_.GREEN,C_.RED],kind='col',fmt='0.0"%"',fs=12,stacked=True,gap=70,axmax=100)
    sub_note(sl,('* NID Dec: '+(f'{nrep} of {ntot} UCs reported so far (control room, before catch-up). ' if nrep else 'not reported yet. ')+'Same-day coverage benchmark: 40% or more of recorded missed children.'),6260000)
    slides.append(sl)
    # ---------- 2. UC bar charts (current campaign only) ----------
    def uc_charts(title,sub,fld,thr,label):
        if d=='ALL':
            DD=['HANGU','KARAK','KOHAT','KURRAM','ORAKZAI']; items=[]; T=[0,0,0,0]
            for dd in DD:
                vs=[v for k,v in DEC.items() if k.startswith(dd+'|')]
                if not vs: continue
                tg=sum(v['tg'] for v in vs); hh=sum(v['hh'] for v in vs); sd=sum(v['sd'] for v in vs); rc=sum(v['rec'] for v in vs)
                val=100*(hh+sd)/tg if fld=='cov' else (100*sd/rc if rc else None)
                if val is not None: items.append((dd.title(),val))
                T[0]+=tg;T[1]+=hh;T[2]+=sd;T[3]+=rc
            items.sort(key=lambda a:-a[1])
            tot=100*(T[1]+T[2])/T[0] if fld=='cov' and T[0] else (100*T[2]/T[3] if T[3] else None)
            sl=new_slide(prs,tmpl,title.replace(' by UC',' by district, best to worst')+' · Day-1',sub.replace(' by UC',' by district'),PART,d,0)
            if not items:
                box(sl,457200,1500000,11270000,800000,'No district has reported yet.','F3F6F9',C_.GREY,20); slides.append(sl); return
            nb=sum(1 for a in items if a[1]<thr)
            box(sl,457200,1130000,11270000,430000,f'Kohat Division {tot:.1f}% · {nb} of {len(items)} districts below the {thr}% benchmark','F8D7D3' if nb else 'D5F0DD',C_.RED if nb else C_.GREEN,15)
            its=items+[('Division',tot)]
            hbar(sl,457200,1640000,11270000,4500000,[p[0] for p in its],[round(p[1],1) for p in its],[C_.GREEN if p[1]>=thr else C_.RED for p in its],axmax=115,fs=14,gap=40)
            sub_note(sl,f'Green meets the {thr}% benchmark, red is below. '+note,6260000); slides.append(sl); return
        items=sorted([(info(k)['u'],DEC[k][fld]) for k in keys if k in DEC and DEC[k][fld] is not None],key=lambda a:-a[1])
        n=len(items); below=sum(1 for a in items if a[1]<thr)
        if not n:
            sl=new_slide(prs,tmpl,title+' · Day-1',sub,PART,d,0)
            box(sl,457200,1500000,11270000,800000,f'No UC of {dn} has reported Day-1 {label} to the control room yet.','F3F6F9',C_.GREY,20)
            slides.append(sl); return
        pages=chunks(n,20,2)
        for pi,pg in enumerate(pages,1):
            sl=new_slide(prs,tmpl,title+(f' ({pi}/{len(pages)})' if len(pages)>1 else '')+' · Day-1',sub,PART,d,0)
            low=items[-1]
            msg=f'{below} of {n} reporting UCs are below the {thr}% benchmark · lowest: {low[0]} {low[1]:.1f}%'
            box(sl,457200,1130000,11270000,430000,msg,'F8D7D3' if below else 'D5F0DD',C_.RED if below else C_.GREEN,15)
            for ci,(a,b) in enumerate(pg):
                part=items[a:b]
                w=11270000 if len(pg)==1 else 5560000
                x=457200+ci*(5710000)
                hbar(sl,x,1640000,w,4560000,[p[0][:24] for p in part],[round(p[1],1) for p in part],[C_.GREEN if p[1]>=thr else C_.RED for p in part],axmax=max(115,max(p[1] for p in items)*1.12),fs=12,gap=40)
            sub_note(sl,f'Green meets the {thr}% benchmark, red is below. '+note,6260000)
            slides.append(sl)
    uc_charts('HH coverage by UC','NID Dec Day-1 total household coverage (HH + same-day missed) by UC · highest to lowest','cov',95,'HH coverage')
    uc_charts('Same-day missed coverage by UC','NID Dec Day-1 share of recorded missed children covered the same day · highest to lowest','sdm',40,'same-day coverage')
    # ---------- 3. share of UCs achieving benchmark (district level, 3 campaigns) ----------
    def stat(R,fld,thr):
        ks=[k for k in keys if k in R and R[k][fld] is not None]
        b=sum(1 for k in ks if R[k][fld]<thr); return len(ks),b
    sl=new_slide(prs,tmpl,'Share of UCs achieving the benchmark · Day-1','District level · UCs that achieved (green) vs did not achieve (red) the benchmarks · SNID Sep, SNID Nov, NID Dec',PART,d,0)
    for ci,(fld,thr,ttl2) in enumerate((('cov',95,'HH coverage, benchmark 95%'),('sdm',40,'Same-day missed coverage, benchmark 40%'))):
        x=457200+ci*5710000; w=5560000
        cats=[];ach=[];nach=[];la=[];ln=[]
        for lab,R in (('SNID Sep',SEP),('SNID Nov',NOV),('NID Dec',DEC)):
            if lab!='NID Dec' and lab[-3:].lower() not in __import__('ermbuild').CSEL: continue
            g,h=stat(R,fld,thr)
            if g:
                pa=round(100*(g-h)/g); cats.append(lab+('*' if lab=='NID Dec' else '')); ach.append(pa); nach.append(100-pa)
                la.append(f'{pa}% ({g-h} of {g})'); ln.append(f'{100-pa}% ({h} of {g})')
        g,h=stat(DEC,fld,thr)
        txt=f'{ttl2}: NID Dec {100*(g-h)/g:.0f}% of UCs achieved ({g-h} of {g})' if g else f'{ttl2}: NID Dec not reported yet'
        bad=g and h>0
        box(sl,x,1130000,w,620000,txt,'F8D7D3' if bad else ('D5F0DD' if g else 'F3F6F9'),C_.RED if bad else (C_.GREEN if g else C_.GREY),15)
        if cats: C_.stack100(sl,x,1830000,w,4350000,cats,ach,nach,fs=13,gap=55,labs=(la,ln))
    sub_note(sl,'Share = UCs that achieved (or did not achieve) the benchmark ÷ UCs with data. * '+note,6260000)
    slides.append(sl)
    # ---------- 3b. NA and refusals: covered vs still missed ----------
    dk0=[v for k,v in DEC.items() if DALL(k,d)]
    if dk0:
        S=lambda f:sum(v[f] for v in dk0)
        rn,rr_,cn,cr_=S('recna'),S('recref'),S('covna'),S('covref')
        sl=new_slide(prs,tmpl,'NA and refusals: covered vs still missed · Day-1','NID Dec Day-1 · children recorded missed because they were away (NA) or refused',PART,d,0)
        tot_still=(rn-cn)+(rr_-cr_)
        box(sl,457200,1130000,11270000,430000,f'{tot_still:,.0f} children are still missed after same-day coverage: {rn-cn:,.0f} still NA and {rr_-cr_:,.0f} still refusals',"F8D7D3" if tot_still else "D5F0DD",C_.RED if tot_still else C_.GREEN,15)
        tb(sl,457200,1650000,6300000,320000,'Share of recorded children covered the same day vs still missed',14,True,C_.NAVY)
        pn=100*cn/rn if rn else 0; pr=100*cr_/rr_ if rr_ else 0
        C_.stack100(sl,457200,2000000,6300000,3300000,['NA (away)','Refusals'],[round(pn),round(pr)],[100-round(pn),100-round(pr)],fs=14,gap=60,
            labs=([f'{round(pn)}% ({cn:,.0f})',f'{round(pr)}% ({cr_:,.0f})'],[f'{100-round(pn)}% ({rn-cn:,.0f})',f'{100-round(pr)}% ({rr_-cr_:,.0f})']),names=('Covered the same day','Still missed'))
        tb(sl,7050000,1650000,4700000,320000,'Numbers',14,True,C_.NAVY)
        body=[['NA (away)',f'{rn:,.0f}',f'{cn:,.0f}',f'{rn-cn:,.0f}',f'{pn:.1f}%'],['Refusals',f'{rr_:,.0f}',f'{cr_:,.0f}',f'{rr_-cr_:,.0f}',f'{pr:.1f}%'],['Total',f'{rn+rr_:,.0f}',f'{cn+cr_:,.0f}',f'{tot_still:,.0f}',f'{100*(cn+cr_)/(rn+rr_):.1f}%' if rn+rr_ else '–']]
        def cfn(i,j,v):
            if j==3: return {'fill':'F8D7D3','color':C_.RED,'bold':True}
            if j==4: 
                ok=float(v.replace('%',''))>=40 if v!='–' else False
                return {'fill':'D5F0DD' if ok else 'F8D7D3','color':C_.GREEN if ok else C_.RED,'bold':True}
            if i==2: return {'bold':True}
        add_table(sl,['Group','Recorded','Covered same day','Still missed','Same-day %'],body,[1100000,950000,1050000,950000,900000],top=2000000,rowh=620000,sz=14,cellfn=cfn,left=7050000)
        sub_note(sl,'Same-day % = covered ÷ recorded; benchmark 40% (green meets it, red is below). '+note,6260000)
        slides.append(sl)
    # ---------- 4. top-10 NA and refusals ----------
    sl=new_slide(prs,tmpl,'Top 10 UCs with most still NA and still refusals · Day-1','NID Dec Day-1 · children still missed after same-day coverage: still NA and still refusals · highest to lowest',PART,d,0)
    dk=[(k,DEC[k]) for k in keys if k in DEC]
    def top10(x,label,rf,cf,color,hdrname):
        lst=sorted([(v['u'],v['t'],v[rf],v[rf]-v[cf]) for k,v in dk if v[rf]-v[cf]>0],key=lambda a:(-a[3],-a[2],a[0]))[:10]
        tb(sl,x,1130000,5500000,350000,label,17,True,color)
        if not lst:
            box(sl,x,1560000,5500000,700000,'No children are still missed.','F3F6F9',C_.GREY,15); return
        body=[[i+1,u,t.title(),f'{s:,.0f}'] for i,(u,t,r,s) in enumerate(lst)]
        def cf_(i,j,v):
            if j==3 and i<3: return {'fill':'F8D7D3','color':color,'bold':True}
            if j==3: return {'bold':True}
        add_table(sl,[ '#','UC','Tehsil',hdrname],body,[480000,2450000,1500000,1070000],top=1560000,rowh=400000,sz=13,cellfn=cf_,left=x)
    top10(457200,'Top 10 UCs: still NA','recna','covna','B7791F','Still NA')
    top10(6190000,'Top 10 UCs: still refusals','recref','covref',C_.RED,'Still refusals')
    sub_note(sl,'Still NA / still refusals = recorded minus covered the same day (before catch-up). '+note,6260000)
    slides.append(sl)
    return slides

def _afp(DATA,rnd,d):
    # AFP cases reported (dashboard DATA.afp) for the selected days: Day 1-3, and with Day 4 also later days, catch-up and after catch-up
    E=__import__('ermbuild'); ix=[int(x)-1 for x in E.DSET if x in '123']+([3,4,5] if '4' in E.DSET else [])
    return sum(sum(x['a'][j] for j in ix) for x in DATA.get('afp',[]) if x['r']==rnd and (d=='ALL' or x['d']==d))
def dec_summary(d,DATA,rnd='NID Dec 2026'):
    f=RDIR+f'Export_tbl_controlroom {rnd}.csv'
    prof={x['k']:x for x in DATA['prof'] if x['r']==rnd}
    rr=[x for x in csv.DictReader(open(f,encoding='utf-8-sig')) if (d=='ALL' or x['District']==d) and x['Cday'] in __import__('ermbuild').DSET and x['District']+'|'+_norm(x['UC']) in prof]
    if not rr: return None
    _c=_cu(rnd)
    _ck={x['District']+'|'+_norm(x['UC']) for x in rr}
    _a=_ac(rnd); _l=_lo(DATA,rnd); _in=lambda k:k in prof and (d=='ALL' or k.startswith(d+'|'))
    _x={'CovNA059':sum(v[0] for k,v in _c.items() if _in(k))+sum(v[0] for k,v in _a.items() if _in(k))+sum(v[1] for k,v in _l.items() if _in(k)),
        'CovRef059':sum(v[1] for k,v in _c.items() if _in(k))+sum(v[1] for k,v in _a.items() if _in(k)),
        'RecNA059':sum(v[0] for k,v in _l.items() if _in(k))}
    g=lambda c:sum(_n(x[c]) for x in rr)+_x.get(c,0)
    tg=sum(prof[x['District']+'|'+_norm(x['UC'])]['hh'] for x in rr)/3
    hh=g('HH059');sd=g('CovNA059')+g('CovRef059');rec=g('RecNA059')+g('RecRef059')
    sna=g('RecNA059')-g('CovNA059');sref=g('RecRef059')-g('CovRef059')
    ntot=sum(1 for k in prof if DALL(k,d))
    return dict(n=len({x['UC'] for x in rr}),ntot=ntot,tg=tg,hh=hh,sd=sd,tot=hh+sd,pct=100*(hh+sd)/tg,mmp=g('CovMob'),guests=g('Guests'),school=g('VaccinatedSchool'),streets=g('OutofH059'),transit=g('Transit059'),fixed=g('FixSite059'),
       recna=g('RecNA059'),recref=g('RecRef059'),rec=rec,covna=g('CovNA059'),covref=g('CovRef059'),sdpct=100*sd/rec if rec else 0,sna=sna,sref=sref,still=sna+sref,stillrec=100*(sna+sref)/rec if rec else 0,stilltg=100*(sna+sref)/tg,zero=g('ZeroRt'),afp=_afp(DATA,rnd,d))
