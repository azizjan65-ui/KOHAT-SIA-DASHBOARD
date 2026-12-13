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
            out.setdefault(rnd,{})[k]=dict(d=u['d'],t=u['t'],u=u['u'],cov=100*(_n(x['HH059'])+sd)/tgt,sdm=(100*sd/rec if rec else None),recna=_n(x['RecNA059']),recref=_n(x['RecRef059']),covna=_n(x['CovNA059']),covref=_n(x['CovRef059']),tg=tgt,hh=_n(x['HH059']),sd=sd,rec=rec)
    return out
def part1(d,prs,tmpl,E,DATA,slide4=None,cov=[None]):
    import math
    from ermbuild import new_slide,add_table,tb,CAMP
    import charts as C_
    from charts import hbar,multi,box,chunks
    if cov[0] is None: cov[0]=load_cov(DATA)
    C=cov[0]; dn=d.title()
    SEP,NOV,DEC=C['SNID Sep 2026'],C['SNID Nov 2026'],C['NID Dec 2026']
    nrep=sum(1 for k in DEC if k.startswith(d+'|')); ntot=len({(x.get('u') or x.get('n')) for x in DATA['uc'] if x.get('r')=='NID Dec 2026' and str(x.get('d','')).upper()==d.upper()}) or sum(1 for k in NOV if k.startswith(d+'|'))
    note=f'NID Dec: {nrep} of {ntot} UCs have reported Day-1 coverage so far; only those UCs are shown.' if nrep else 'NID Dec Day-1 coverage: no UC of this district has reported yet.'
    keys=sorted({k for k in list(SEP)+list(NOV)+list(DEC) if k.startswith(d+'|')})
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
    rec=rows.get('Total recorded missed',[None]*3); cvd=rows.get('Total covered missed',[None]*3); stl=rows.get('Total still missed',[None]*3)
    sl=new_slide(prs,tmpl,'What happened to the missed children · Day-1','Recorded missed children: covered the same day vs still missed · SNID Sep, SNID Nov and NID Dec','PART 1 · COVERAGES',d,0)
    camps=['SNID Sep','SNID Nov','NID Dec' if nrep or True else 'NID Dec']
    ok=[i for i in range(3) if rec[i]]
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
    # ---------- 3. share of UCs achieving benchmark (stacked bars) ----------
    teh=sorted({info(k)['t'] for k in keys})
    def stat(R,fld,thr,t=None):
        ks=[k for k in keys if k in R and R[k][fld] is not None and (t is None or info(k)['t']==t)]
        b=sum(1 for k in ks if R[k][fld]<thr); return len(ks),b
    sl=new_slide(prs,tmpl,'Share of UCs achieving the benchmark · Day-1','Share of UCs that achieved (green) and did not achieve (red) the 95% HH coverage and 40% same-day coverage benchmarks · by tehsil',PART,d,0)
    for ci,(fld,thr,ttl2) in enumerate((('cov',95,'HH coverage, benchmark 95%'),('sdm',40,'Same-day missed coverage, benchmark 40%'))):
        x=457200+ci*5710000; w=5560000
        cats=[];ach=[];nach=[]
        for t in teh+[None]:
            g,h=stat(DEC,fld,thr,t)
            if g: cats.append(f'{t or "District"} ({g} UCs)'); nach.append(round(100*h/g)); ach.append(100-round(100*h/g))
        for lab,R in (('SNID Nov',NOV),('SNID Sep',SEP)):
            g,h=stat(R,fld,thr)
            if g: cats.append(f'District {lab} ({g} UCs)'); nach.append(round(100*h/g)); ach.append(100-round(100*h/g))
        g,h=stat(DEC,fld,thr)
        txt=f'{ttl2}: NID Dec {100*(g-h)/g:.0f}% of UCs achieved ({g-h} of {g})' if g else f'{ttl2}: NID Dec not reported yet'
        bad=g and h>0
        box(sl,x,1130000,w,620000,txt,'F8D7D3' if bad else ('D5F0DD' if g else 'F3F6F9'),C_.RED if bad else (C_.GREEN if g else C_.GREY),15)
        if cats: C_.stack100(sl,x,1830000,w,4350000,cats,ach,nach,fs=12)
    sub_note(sl,'Share = UCs that achieved (or did not achieve) the benchmark ÷ UCs with data. '+note,6260000)
    slides.append(sl)
    # ---------- 3b. extra analysis: NA / refusals and tehsil coverage ----------
    dk0=[v for k,v in DEC.items() if k.startswith(d+'|')]
    if dk0:
        S=lambda f:sum(v[f] for v in dk0)
        rn,rr_,cn,cr_=S('recna'),S('recref'),S('covna'),S('covref')
        sl=new_slide(prs,tmpl,'NA and refusals: covered vs still missed · Day-1','NID Dec Day-1 · children recorded missed because they were away (NA) or refused',PART,d,0)
        tot_still=(rn-cn)+(rr_-cr_)
        box(sl,457200,1130000,11270000,430000,f'{tot_still:,.0f} children are still missed after same-day coverage: {rn-cn:,.0f} still NA and {rr_-cr_:,.0f} still refusals',"F8D7D3" if tot_still else "D5F0DD",C_.RED if tot_still else C_.GREEN,15)
        tb(sl,457200,1640000,5400000,300000,'Number of children',14,True,C_.NAVY)
        tb(sl,6200000,1640000,5500000,300000,'Same-day coverage of each group (%), benchmark 40%',14,True,C_.NAVY)
        multi(sl,457200,1950000,5500000,4200000,['NA (away)','Refusals'],[('Covered same day',[cn,cr_]),('Still missed',[rn-cn,rr_-cr_])],[C_.GREEN,C_.RED],kind='bar',fmt='#,##0;;',fs=13,stacked=True,gap=60)
        pn=100*cn/rn if rn else 0; pr=100*cr_/rr_ if rr_ else 0
        hbar(sl,6200000,1950000,5500000,2300000,['NA (away)','Refusals'],[round(pn,1),round(pr,1)],[C_.GREEN if pn>=40 else C_.RED,C_.GREEN if pr>=40 else C_.RED],axmax=120,fs=14,gap=60)
        sub_note(sl,f'Recorded: NA {rn:,.0f}, refusals {rr_:,.0f}. Green meets the 40% same-day benchmark, red is below. '+note,6260000)
        slides.append(sl)
        sl=new_slide(prs,tmpl,'Coverage by tehsil · Day-1','NID Dec Day-1 · total HH coverage and same-day missed coverage by tehsil',PART,d,0)
        T={}
        for v in dk0:
            z=T.setdefault(v['t'].title(),dict(tg=0,hh=0,sd=0,rec=0,n=0)); z['tg']+=v['tg'];z['hh']+=v['hh'];z['sd']+=v['sd'];z['rec']+=v['rec'];z['n']+=1
        z=dict(tg=sum(v['tg'] for v in T.values()),hh=sum(v['hh'] for v in T.values()),sd=sum(v['sd'] for v in T.values()),rec=sum(v['rec'] for v in T.values()),n=len(dk0))
        T[dn+' (district)']=z
        names=list(T); cv=[round(100*(T[t]['hh']+T[t]['sd'])/T[t]['tg'],1) if T[t]['tg'] else 0 for t in names]; sdv=[round(100*T[t]['sd']/T[t]['rec'],1) if T[t]['rec'] else 0 for t in names]
        lab=[f"{t} ({T[t]['n']} UCs)" for t in names]
        tb(sl,457200,1130000,5500000,330000,'Total HH coverage, benchmark 95%',15,True,C_.NAVY)
        tb(sl,6200000,1130000,5500000,330000,'Same-day missed coverage, benchmark 40%',15,True,C_.NAVY)
        hbar(sl,457200,1500000,5500000,4600000,lab,cv,[C_.GREEN if v>=95 else C_.RED for v in cv],axmax=125,fs=13,gap=60)
        hbar(sl,6200000,1500000,5500000,4600000,lab,sdv,[C_.GREEN if v>=40 else C_.RED for v in sdv],axmax=125,fs=13,gap=60)
        sub_note(sl,'Green meets the benchmark, red is below. '+note,6260000)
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
