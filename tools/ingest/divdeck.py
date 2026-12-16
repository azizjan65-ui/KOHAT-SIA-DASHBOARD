import collections
import ermbuild as E
import cov as _cov
import charts as C_
from pptx.util import Emu,Pt
from pptx.enum.text import PP_ALIGN
DISTS=E.DISTS; GN=[d.title() for d in DISTS]+['Division']; GK=DISTS+[None]
CAMPS=[c for c in [('SNID Sep 2026','Sep'),('SNID Nov 2026','Nov'),('NID Dec 2026','Dec')] if c[1]=='Dec' or c[1].lower() in E.CSEL]
NC=len(CAMPS)
n=E.n; fmt=E.fmt
OKF='D5F0DD'; BADF='F8D7D3'
def _num(v,kind):
    if v is None: return '–'
    return f'{v:.1f}%' if kind=='p' else f'{int(round(v)):,}'
def gtable(prs,hdr,title,sub,part,dn,rows,rulefn=None,rowh=330000,sz=9,hascat=False):
    """rows: [(cat,label,kind,[ [v_sep,v_nov,v_dec] x5 groups ])]"""
    sl=E.new_slide(prs,hdr,title,sub,part,dn)
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.dml.color import RGBColor
    from pptx.util import Pt
    catw=1050000 if hascat else 0; indw=1750000 if hascat else 2000000; nw=1740000//NC; sp=60000; left=230000; top=1130000
    cw=([catw] if hascat else [])+[indw]
    for g in range(5):
        cw+=[nw]*NC+([sp] if g<4 else [])
    base=2 if hascat else 1
    for g in range(5):
        x=left+catw+indw+g*(NC*nw+sp)
        sh=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,Emu(x),Emu(top),Emu(NC*nw),Emu(300000))
        sh.fill.solid(); sh.fill.fore_color.rgb=RGBColor.from_string(E.NAVY); sh.line.fill.background()
        tf=sh.text_frame; p=tf.paragraphs[0]; p.alignment=PP_ALIGN.CENTER; r=p.add_run(); r.text=GN[g]; r.font.size=Pt(11); r.font.bold=True; r.font.name='Calibri'; r.font.color.rgb=RGBColor.from_string('FFFFFF')
        tf.margin_top=tf.margin_bottom=0
    body=[]; prev=None
    for cat,lab,kind,vals in rows:
        row=([cat if cat!=prev else ''] if hascat else [])+[lab]
        prev=cat
        for g in range(5):
            row+=[_num(vals[g][c],kind) for c in range(NC)]+([''] if g<4 else [])
        body.append(row)
    def mp(j):
        o=j-base
        if o<0: return None
        return o//(NC+1),o%(NC+1)
    def cf(i,j,v):
        if hascat and j==0: return dict(fill='DCE6EE',color=E.NAVY,bold=True)
        if j==base-1: return dict(bold=True)
        g,c=mp(j)
        if c==NC: return dict(fill='FFFFFF')
        lab=rows[i][1]; val=rows[i][3][g][c]
        o={}
        if rulefn and val is not None:
            f=rulefn(lab,val)
            if f: o['fill']=f
        if c==NC-1: o['bold']=True
        return o or None
    hd=(['Category'] if hascat else [])+['Indicator']
    for g in range(5): hd+=[l for _,l in CAMPS]+(['']  if g<4 else [])
    t2=E.add_table(sl,hd,body,cw,top=top+300000,rowh=rowh,sz=sz,cellfn=cf,left=left)
    from pptx.dml.color import RGBColor as _R
    for ri,r in enumerate(t2.rows):
        for j,c in enumerate(r.cells):
            c.margin_left=c.margin_right=Emu(18000)
            if not c.text.strip() and not c.is_spanned:
                _p=c.text_frame.paragraphs[0]
                if not _p.runs: _r=_p.add_run(); _r.text=' '
                for _r in _p.runs:
                    _r.font.size=Pt(4)
                    if not _r.text: _r.text=' '
            if rowh<300000: c.margin_top=c.margin_bottom=Emu(8000)
            if j>=base:
                for p in c.text_frame.paragraphs: p.alignment=PP_ALIGN.CENTER
                if mp(j)[1]==NC and ri==0: c.fill.solid(); c.fill.fore_color.rgb=_R.from_string('FFFFFF')
    if hascat:
        i=0
        while i<len(rows):
            j=i
            while j+1<len(rows) and rows[j+1][0]==rows[i][0]: j+=1
            if j>i: t2.cell(i+1,0).merge(t2.cell(j+1,0))
            i=j+1
    return sl
def cov_rows(keys_labels,kind_map):
    S=[[ _cov.dec_summary(dd or 'ALL',E.DATA,rnd) for rnd,_ in CAMPS] for dd in GK]
    for g,dd in enumerate(GK):
        for c,(rnd,_) in enumerate(CAMPS):
            if S[g][c]:
                U=[u for u in E.DATA['uc'] if u['r']==rnd and (not dd or dd=='ALL' or u['d']==dd)]
                S[g][c]['lor']=sum((u.get('lor') or 0) for u in U); S[g][c]['loc']=sum((u.get('loc') or 0) for u in U); S[g][c]['lo']=sum((u.get('lo') or 0) for u in U)
    out=[]
    for cat,lab,key,kind in keys_labels:
        out.append((cat,lab,kind,[[ (S[g][c][key] if S[g][c] else None) for c in range(NC)] for g in range(5)]))
    return out
def part1_tables(prs,hdr,dn):
    H='HH Coverages'; O='Other Coverages'
    r3=cov_rows([(H,'Daily target (HH)','tg','n'),(H,'Coverage (HH)','hh','n'),(H,'Same-day coverage: missed children','sd','n'),(H,'Total coverage (HH)','tot','n'),(H,'% total HH coverage','pct','p'),
        (O,'MMP covered','mmp','n'),(O,'Guests covered','guests','n'),(O,'Vaccinated at school','school','n'),(O,'Vaccinated in streets','streets','n'),(O,'Vaccinated at transit points','transit','n'),(O,'Vaccinated at fixed centres','fixed','n')],None)
    s3=gtable(prs,hdr,'Summary of HH and other coverages by district · Day-1','Comparison with last 2 campaigns · same days · district-wise','PART 1 · COVERAGES',dn,r3,lambda l,v:(OKF if v>=95 else BADF) if l.startswith('% total') else None,hascat=True)
    E.tb(s3,230000,5900000,11700000,300000,'MMP coverage is not included in total coverage. Green = 95% benchmark met, red = not met. NID Dec: control room data before catch-up.',10)
    A='Recorded missed'; B='Covered missed'; Cc='Still missed'
    r4=cov_rows([(A,'Recorded NA','recna','n'),(A,'Recorded refusals','recref','n'),(A,'Total recorded missed','rec','n'),(B,'Covered NA','covna','n'),(B,'Covered refusals','covref','n'),(B,'Total covered missed','sd','n'),
        (B,'% same-day missed coverage','sdpct','p'),(Cc,'Still NA','sna','n'),(Cc,'Still refusals','sref','n'),(Cc,'Total still missed','still','n'),(Cc,'% still missed vs recorded','stillrec','p'),(Cc,'% still missed vs HH target','stilltg','p'),('Other','Zero dose children','zero','n'),('Other','AFP cases reported','afp','n')]+([('Other','Leftover recorded','lor','n'),('Other','Leftover covered','loc','n'),('Other','Still leftover','lo','n')] if E.DAY in ('123','1234') else []),None)
    s4=gtable(prs,hdr,'Summary of missed children by district · Day-1','Comparison with last 2 campaigns · same days · district-wise','PART 1 · COVERAGES',dn,r4,lambda l,v:(OKF if v>=40 else BADF) if l.startswith('% same-day') else None,rowh=(300000 if len(r4)<=15 else 232000 if len(r4)<=16 else 212000),sz=(9 if len(r4)<=15 else 8 if len(r4)<=16 else 6),hascat=True)
    E.tb(s4,230000,(6000000 if len(r4)<=15 else 6330000 if len(r4)<=16 else 5950000),11700000,300000,'Same-day missed coverage benchmark: 40% or more (green). Still missed = recorded minus covered the same day, before catch-up.'+(' Final cumulative: covered includes catch-up, after-catch-up and leftover-area coverage; recorded includes leftover-area children.' if E.DAY=='1234' else ''),10)
    return [s3,s4]
def dec_cov():
    return _cov.load_cov(E.DATA)['NID Dec 2026']
def agg(DEC,dd):
    vs=[v for k,v in DEC.items() if dd is None or k.startswith(dd+'|')]
    return vs
def part1_charts(prs,hdr,dn):
    DEC=dec_cov(); out=[]
    # slide 5: what happened to missed children (current campaign)
    cats=[];ach=[];nach=[];la=[];ln=[]
    for dd,g in zip(GK,GN):
        vs=agg(DEC,dd)
        if not vs: continue
        rec=sum(v['rec'] for v in vs); sd=sum(v['sd'] for v in vs)
        if not rec: continue
        p=round(100*sd/rec); cats.append(g); ach.append(p); nach.append(100-p); la.append(f'{p}% ({sd:,.0f})'); ln.append(f'{100-p}% ({rec-sd:,.0f})')
    sl=E.new_slide(prs,hdr,'What happened to the missed children · Day-1','NID Dec · recorded missed children: covered the same day vs still missed · district-wise','PART 1 · COVERAGES',dn)
    tv=agg(DEC,None); rec=sum(v['rec'] for v in tv); sd=sum(v['sd'] for v in tv)
    C_.box(sl,457200,1130000,11270000,430000,f'Kohat Division: {rec:,.0f} missed children recorded · {sd:,.0f} ({100*sd/rec:.1f}%) covered the same day · {rec-sd:,.0f} still missed',OKF if 100*sd/rec>=40 else BADF,E.GREEN if 100*sd/rec>=40 else E.RED,15)
    C_.stack100(sl,457200,1700000,11270000,4400000,cats,ach,nach,fs=14,gap=45,labs=(la,ln),names=('Covered the same day','Still missed'))
    E.tb(sl,457200,6260000,11200000,300000,'Share of recorded missed children (number of children in brackets). Same-day benchmark: 40% or more. Before catch-up.',11)
    out.append(sl)
    # slide 8: share of UCs achieving benchmark (current campaign, district-wise)
    sl=E.new_slide(prs,hdr,'Share of UCs achieving the benchmark · Day-1','NID Dec · UCs that achieved (green) vs did not achieve (red) · district-wise','PART 1 · COVERAGES',dn)
    for ci,(fld,thr,ttl) in enumerate((('cov',95,'HH coverage, benchmark 95%'),('sdm',40,'Same-day missed coverage, benchmark 40%'))):
        x=457200+ci*5710000; w=5560000
        cats=[];ach=[];nach=[];la=[];ln=[]
        for dd,g in zip(GK,GN):
            vs=[v for v in agg(DEC,dd) if v[fld] is not None]
            if not vs: continue
            ok=sum(1 for v in vs if v[fld]>=thr); m=len(vs); p=round(100*ok/m)
            cats.append(g); ach.append(p); nach.append(100-p); la.append(f'{p}% ({ok} of {m})'); ln.append(f'{100-p}% ({m-ok} of {m})')
        allv=[v for v in agg(DEC,None) if v[fld] is not None]; ok=sum(1 for v in allv if v[fld]>=thr)
        C_.box(sl,x,1130000,w,620000,f'{ttl}: Division {100*ok/len(allv):.0f}% of UCs achieved ({ok} of {len(allv)})',OKF if ok==len(allv) else BADF,E.GREEN if ok==len(allv) else E.RED,15)
        C_.stack100(sl,x,1830000,w,4350000,cats,ach,nach,fs=13,gap=45,labs=(la,ln))
    E.tb(sl,457200,6260000,11200000,300000,'Share = UCs that achieved (or did not achieve) the benchmark ÷ UCs with data, per district.',11)
    out.append(sl)
    # slide 9: NA and refusals by district
    sl=E.new_slide(prs,hdr,'NA and refusals: covered vs still missed · Day-1','NID Dec · children recorded missed because they were away (NA) or refused · district-wise','PART 1 · COVERAGES',dn)
    body=[]
    tot=[0]*6
    for dd,g in zip(GK,GN):
        vs=agg(DEC,dd)
        rn=sum(v['recna'] for v in vs); cn=sum(v['covna'] for v in vs); rr=sum(v['recref'] for v in vs); cr=sum(v['covref'] for v in vs)
        body.append([g,f'{rn:,.0f}',f'{cn:,.0f}',f'{rn-cn:,.0f}',f'{100*cn/rn:.1f}%' if rn else '–',f'{rr:,.0f}',f'{cr:,.0f}',f'{rr-cr:,.0f}',f'{100*cr/rr:.1f}%' if rr else '–',f'{rn-cn+rr-cr:,.0f}',f'{100*(cn+cr)/(rn+rr):.1f}%' if rn+rr else '–'])
    def cf(i,j,v):
        if body[i][0]=='Division': o=dict(fill='DCE6EE',color=E.NAVY,bold=True)
        else: o={}
        if j in(4,8,10) and v!='–' and body[i][0]!='Division': o.update(fill=OKF if float(v[:-1])>=40 else BADF,bold=True)
        if j in(3,7,9): o.update(color=E.RED,bold=True)
        return o or None
    E.add_table(sl,['District','NA recorded','NA covered same day','Still NA','NA same-day %','Refusals recorded','Refusals covered same day','Still refusals','Refusal same-day %','Total still missed','Same-day %'],body,[1300000,1000000,1050000,900000,1000000,1000000,1100000,950000,1050000,1000000,950000],top=1400000,rowh=560000,sz=12,cellfn=cf,left=230000)
    E.tb(sl,457200,5500000,11200000,500000,'Same-day % = covered ÷ recorded; benchmark 40% (green meets it, red is below). Before catch-up.',11)
    out.append(sl)
    return out
def sep_rows():
    return [x for x in E.load('/tmp/icx/ICM SNID Sep 2026/*.csv') if x['g1_dayofwork'] in E.DSET and x['district_name'] in DISTS]
def icm_tables(prs,hdr,dn):
    RA={'Sep':sep_rows(),'Nov':E.nov_icm,'Dec':E.dec_icm}; R=[RA[l] for _,l in CAMPS]
    ST=[[E.icm_stats(E.D(R[c],dd) if dd else R[c]) for c in range(NC)] for dd in GK]
    def mk(defs): return [(None,lab,kind,[[ (f(ST[g][c]) ) for c in range(NC)] for g in range(5)]) for lab,kind,f in defs]
    pc=lambda a,b:(100*a/b if b else None)
    d11=[('Total clusters taken','n',lambda s:s['cl']),('Total children checked','n',lambda s:s['ch']),('Total vaccinated children','n',lambda s:s['vac']),('Total missed','n',lambda s:s['miss']),
         ('% on recall','p',lambda s:pc(s['vac'],s['ch'])),('Seen %','p',lambda s:pc(s['fm'],s['seen'])),('Missed: team did not visit house (NT)','n',lambda s:s['nt']),('Team visited but missed child (TVBMC)','n',lambda s:s['tv']),('Fake finger marking (FFM)','n',lambda s:s['ffm'])]
    rule=lambda l,v:((OKF if v>=90 else BADF) if l in('% on recall','Seen %') else ((OKF if v==0 else BADF) if l.startswith(('Missed:','Team visited','Fake')) else None))
    s11=gtable(prs,hdr,'Summary of ICM performance by district · Day-1','Comparison with last 2 campaigns · same days · district-wise','PART 2 · ICM',dn,mk(d11),rule,rowh=380000)
    E.tb(s11,230000,5900000,11700000,300000,'Benchmarks: recall and finger-mark seen 90% or more; no missed house, TVBMC or FFM. Green = met, red = not met.',10)
    d12=[('Total missed','n',lambda s:s['miss']),('Total NT reported','n',lambda s:s['nt']),('% of NT','p',lambda s:pc(s['nt'],s['miss'])),('Total TVBMC reported','n',lambda s:s['tv']),('% of TVBMC','p',lambda s:pc(s['tv'],s['miss'])),
         ('Total NA reported','n',lambda s:s['na']),('% of NA','p',lambda s:pc(s['na'],s['miss'])),('Total refusals reported','n',lambda s:s['ref']),('% of refusals','p',lambda s:pc(s['ref'],s['miss']))]
    s12=gtable(prs,hdr,'Breakdown of missed children during ICM by district · Day-1','Comparison with last 2 campaigns · same days · district-wise','PART 2 · ICM',dn,mk(d12),None,rowh=380000)
    E.tb(s12,230000,5900000,11700000,300000,'NA = children away; NT = team did not visit the house; TVBMC = Team Visited But Missed the Child. Percentages are shares of all missed children recorded during ICM.',10)
    # slide 14: share of UCs below 90% recall, current campaign, district-wise
    sl=E.new_slide(prs,hdr,'Share of UCs below 90% ICM recall · Day-1','NID Dec · UCs that achieved (green) vs did not achieve (red) 90% ICM recall · district-wise','PART 2 · ICM',dn)
    cats=[];ach=[];nach=[];la=[];ln=[];TA=TM=0
    for dd,g in zip(GK,GN):
        by=collections.defaultdict(list)
        for x in (E.D(E.dec_icm,dd) if dd else E.dec_icm): by[(x['district_name'],x['uc_name'])].append(x)
        v=[E.icm_stats(z) for z in by.values()]; v=[s for s in v if s['ch']]
        if not v: continue
        ok=sum(1 for s in v if 100*s['vac']/s['ch']>=90); m=len(v); p=round(100*ok/m)
        cats.append(g); ach.append(p); nach.append(100-p); la.append(f'{p}% ({ok} of {m})'); ln.append(f'{100-p}% ({m-ok} of {m})')
        if dd is None: TA,TM=ok,m
    C_.box(sl,457200,1130000,11270000,430000,f'Kohat Division: {TA} of {TM} monitored UCs achieved 90% ICM recall ({100*TA/TM:.0f}%)',OKF if TA==TM else BADF,E.GREEN if TA==TM else E.RED,15)
    C_.stack100(sl,457200,1700000,11270000,4400000,cats,ach,nach,fs=14,gap=45,labs=(la,ln))
    E.tb(sl,457200,6260000,11200000,300000,'Share = UCs at or above (or below) 90% ICM recall ÷ UCs monitored by ICM, per district.',11)
    return s11,s12,sl
def catchup_table(prs,hdr,dn,cr):
    sl=E.new_slide(prs,hdr,'Catch-up clusters: 0/0 and locked houses · Day-1',f'{E.CAMP} · monitors re-checked the 0/0 (zero-dose) and locked houses listed by the teams','PART 2 · ICM',dn)
    rd=[]
    for dd in DISTS+[None]:
        rr=[x for x in cr if (dd is None or x['district_name']==dd) and x['hh_type'] in('1','2')]
        nm=[x for x in rr if x['finding']=='0']
        rd.append([dd.title() if dd else 'Division',len({x['unique_id'] for x in rr}),f'{len(rr):,}',len(nm),E.pct(len(nm),len(rr),2) or '–',len({x['uc_name'] for x in nm})])
    def cf(i,j,v):
        if rd[i][0]=='Division': return dict(fill='DCE6EE',color=E.NAVY,bold=True)
        if j in(3,5) and int(str(v).replace(',',''))>0: return dict(color=E.RED,bold=True)
    E.add_table(sl,['District','Clusters','HH checked','HH not matched','% not matched','UCs with mismatch'],rd,[1870000,1550000,1710000,1710000,1710000,1790000],top=1130000,rowh=530000,sz=16,cellfn=cf,left=815000)
    E.tb(sl,457200,5330000,6200000,600000,"Matched = the monitor confirmed what the team recorded for the 0/0 or locked house. Not matched = the monitor's finding differed.",12)
    return sl
AIC_IND=[('Vaccine carrier',lambda x:x['is_vacc_carrier']=='1'),('OPV vials',lambda x:x['is_opv_vials']=='1'),('Cold chain maintained',lambda x:x['is_coldchain_within_vacc_cntr']=='1'),
 ('Finger markers',lambda x:x['is_finger_marker']=='1'),('Microplan updated copy',lambda x:x['is_microplan_u_copy']=='1'),('Checklist completed',lambda x:x['g1_Comp_tm_hhform']=='1'),
 ('Name and ID match',lambda x:x['g_name_match']=='1'),('Supervisor supported teams',lambda x:x['g1_sup_suprvsn']=='1'),('Quality of IPC skills',lambda x:n(x['g_ipc_team'])>=1)]
TEAM_IND=[('Female','g1_team_composition_female'),('Adult (above 18 years)','g1_team_composition_adult'),('Name matches ID','g1_NamesMP_match'),('Quality of markers','g1_quality_marker'),('Trained','g1_T_memTrained'),
 ('Cold chain: approved carrier','cc:NEOC approved'),('Cold chain: lid and seal','cc:Lid and seal'),('Cold chain: no water inside','cc:No water'),('OPV dry','g1_opv_dry_dry'),('Valid VVM','g1_opv_dry_valid_vvm'),('Intact label','g1_opv_dry_intact'),
 ('Vial properly recapped','g1_opv_dry_re_capped'),('Vacc. children matched with doses','g1_matched_admin_team'),('Tally sheet filling','g1_t_sheet_accurate'),('Vitamin-A administered','g1_vitamin_a'),('Record of missed children','g1_T_recordedMissed'),
 ('Location in route map','g1_T_mapAvailable'),('Proper workload','g1_Tworkload'),('Asking newborn, NA, SC','g2_T_chiledAwayHome'),('Asking AFP and EI zero dose','g2_T_rmAFP'),('Marker used for FM only','g2_T_markerUsed'),
 ('Marking FM fully','g2_T_CfMarked'),('Minimizing vaccine wastage','g2_T_childVaccinatedToday')]
def _tm(rows,c):
    if c.startswith('cc:'):
        a=[x for x in rows if x.get('cold_chain','')!='']; return sum(1 for x in a if c[3:] in x['cold_chain']),len(a)
    a=[x for x in rows if x[c] in('0','1')]; return sum(1 for x in a if x[c]=='1'),len(a)
def proc_tables(prs,hdr,dn):
    dl=E.DAYTXT
    AICC=[x for x in E.load('/tmp/nd/ICM AIC*/*.csv') if x['g1_Cday'] in E.DSET]; TEAMC=[x for x in E.load('/tmp/nd/ICM Team*/*.csv') if x['g1_day'] in E.DSET]
    cum=' (cumulative)' if len(E.DAY)>1 else ''
    out=[]
    def make(title,rowsfn,inds,label,bmfn,per,pctonly=False):
        pages=[inds[i:i+per] for i in range(0,len(inds),per)]
        for pi,pg in enumerate(pages,1):
            sl=E.new_slide(prs,hdr,title+(f' ({pi}/{len(pages)})' if len(pages)>1 else '')+' · '+dl+cum,f'{E.CAMP} · {dl}{cum} · '+('% of')+f' {label} meeting each indicator','PART 3 · PROCESS INDICATORS',dn)
            body=[];vals=[]
            for dd,g in zip(GK,GN):
                rr=rowsfn(dd)
                row=[g,len(rr)]; vr=[]
                for nm,f in pg:
                    a,b=f(rr); row.append(f'{100*a/b:.0f}%' if b else '–'); vr.append((nm,round(100*a/b) if b else None))
                body.append(row); vals.append(vr)
            def cf(i,j,v):
                if j<2: return dict(bold=True,fill='E8F1EE') if body[i][0]=='Division' else (dict(bold=True) if j==0 else None)
                nm,p=vals[i][j-2]
                if p is None: return None
                return dict(fill=OKF if p>=bmfn(nm) else BADF,bold=body[i][0]=='Division')
            nc=len(pg); cw0=[1350000,1250000]; w=(11500000-sum(cw0))//nc
            E.add_table(sl,['District',f'# of {label} monitored']+[nm for nm,_ in pg],body,cw0+[w]*nc,top=1250000,rowh=620000,sz=12 if nc<=6 else 10,cellfn=cf,left=350000)
            E.tb(sl,457200,5750000,11200000,400000,'Green meets the benchmark (100%'+('; Female 80%' if label=='teams' else '')+'), red is below.',11)
            out.append(sl)
    aic=lambda dd:E.D(AICC,dd) if dd else AICC
    tm=lambda dd:E.D(TEAMC,dd) if dd else TEAMC
    make('AIC monitoring by district',aic,[(nm,(lambda f:(lambda rr:(sum(1 for x in rr if f(x)),len(rr))))(f)) for nm,f in AIC_IND],'AICs',lambda nm:100.0,9,True)
    aic_out=out[:]; 
    out2=[]; out.clear()
    make('Team monitoring by district',tm,[(nm,(lambda c:(lambda rr:_tm(rr,c)))(c)) for nm,c in TEAM_IND],'teams',lambda nm:80.0 if nm=='Female' else 100.0,12,True)
    return aic_out,out[:]
