import sys,json,collections,re
sys.path.insert(0,'/home/claude')
from icmlib import *
def clusters(rows):
    c=collections.OrderedDict()
    for x in rows: c.setdefault(x['unique_id'],[]).append(x)
    return c
def cl_stats(v):
    tv=sum(n(y['team_miss_child']) for y in v); aw=sum(n(y['child_away']) for y in v); rf=sum(n(y['refusal']) for y in v); nt=sum(n(y['team_miss_house']) for y in v)
    return dict(tv=tv,away=aw,ref=rf,nt=nt,ma=1 if nt>0 else 0,pa=1 if (tv+aw+rf>=3 and tv>=1) else 0)
def icm_rows(rows,rnd):
    out=[];g=collections.defaultdict(list)
    for x in rows: g[(x['district_name'],x['tehsil_name'],int(n(x['g1_dayofwork'])))].append(x)
    for (d,t,y),v in sorted(g.items()):
        st=icm_stats(v);cs=clusters(v);cst=[cl_stats(c) for c in cs.values()]
        first=[c[0] for c in cs.values()]
        out.append(dict(r=rnd,d=d,t=t,y=y,cl=st['cl'],hh=len(v),seen=st['ch'],vac=st['vac'],nt=st['nt'],tv=st['tv'],nth=sum(1 for x in v if n(x['team_miss_house'])>0),ts=st['seen'],fm=st['fm'],ff=st['ffm'],
          nr=sum(n(x['number_no_response_houses']) for x in first),dw=sum(n(x['number_dont_want_participate_houses']) for x in first),ma=sum(c['ma'] for c in cst),pa=sum(c['pa'] for c in cst),
          away=st['na'],ref=st['ref'],dm=sum(1 for x in v if x['doormarked']=='yes'),aw=sum(1 for x in v if x['campaign_awareness']=='1'),awn=len(v)))
    return out

def cup_rows(rows,rnd):
    g=collections.defaultdict(list);out=[]
    for x in rows: g[(x['district_name'],x['tehsil_name'],int(n(x['g1_dayofwork'])))].append(x)
    for (d,t,y),v in sorted(g.items()):
        out.append(dict(r=rnd,d=d,t=t,y=y,cl=len({x['unique_id'] for x in v}),hh=len(v),fd=sum(1 for x in v if x['finding']=='0'),fv=sum(n(x['f_vaccinated']) for x in v),fu=sum(n(x['f_un_vaccinated']) for x in v),tc=sum(n(x['total_children']) for x in v)))
    return out
def icz_rows(rows,rnd):
    out=[]
    g=collections.defaultdict(list)
    for x in rows:
        ty='00' if x['hh_type']=='1' else 'LOCK' if x['hh_type']=='2' else None
        if not ty: continue
        y=int(n(x['g1_dayofwork']))
        for yy in (y,): g[(x['district_name'],x['tehsil_name'],yy,ty)].append(x)
    for (d,t,y,ty),v in sorted(g.items()):
        mm=[x for x in v if x['finding']=='0']
        out.append(dict(r=rnd,d=d,t=t,y=y,ty=ty,ck=len(v),nm=len(mm),ch=sum(n(x['total_children']) for x in mm),v=sum(n(x['f_vaccinated']) for x in mm),u=sum(n(x['f_un_vaccinated']) for x in mm),m=sum(n(x['total_children_mon']) for x in mm)))
    return out

def cadre(t):
    if t=='District Polio Officer': return 'DPO (District Polio Officer)'
    if t=='District NSTOP Officer': return 'NSTOP'
    if t in ('UCPO','UCSP','TTSP/TUSP','DCF','CCO','Independent Monitor'): return 'UC level partner staff'
    if t in ('UCMO','Area Incharge (AIC)','Other (Specify)'): return 'UC level health staff'
    if t.startswith('TPO'): return 'TPO'
    if t=='TSA': return 'TSA'
    if t=='CBO': return 'CBO'
    if t in ('DHMT Member','DDHO / TFP','CEO/DHO','DSV','EPI'): return 'District level health staff'
    return 'Other cadres'
def icmc_rows(rows,rnd):
    g=collections.defaultdict(list);out=[]
    for x in rows:
        y=int(n(x['g1_dayofwork'])); y=0 if y==4 else y
        g[(x['district_name'],x['tehsil_name'],y,cadre(x['designation_title']))].append(x)
    for (d,t,y,c),v in sorted(g.items()):
        st=icm_stats(v);cst=[cl_stats(cc) for cc in clusters(v).values()]
        out.append(dict(r=rnd,d=d,t=t,y=y,c=c,cl=st['cl'],hh=len(v),seen=st['ch'],vac=st['vac'],nt=st['nt'],nth=sum(1 for x in v if n(x['team_miss_house'])>0),tv=st['tv'],ff=st['ffm'],ma=sum(c_['ma'] for c_ in cst),pa=sum(c_['pa'] for c_ in cst)))
    return out
def icmn_rows(rows,ucd,rnd):
    g=collections.defaultdict(list);out=[]
    for x in rows: g[(x['district_name'],x['tehsil_name'],x['uc_name'],int(n(x['g1_dayofwork'])),x['col_surveyor_name'].strip(),x['designation_title'],x['g1_aic_name'].strip(),x['g1_team_no'])].append(x)
    for (d,t,u,y,mn,dg,an,tn),v in sorted(g.items()):
        nt=sum(n(x['team_miss_house']) for x in v);tv=sum(n(x['team_miss_child']) for x in v)
        if nt>0 or tv>0:
            out.append(dict(r=rnd,d=d,t=t,u=ucd(d,u),y=y,mn=mn,dg=dg,an=an,tn=int(n(tn)),nt=nt,nth=sum(1 for x in v if n(x['team_miss_house'])>0),tv=tv))
    return out
def iczu_rows(rows,ucd,rnd):
    g=collections.defaultdict(int);meta={}
    for x in rows:
        if x['finding']!='0' or x['hh_type'] not in('1','2'): continue
        ty='00' if x['hh_type']=='1' else 'LOCK'
        k=(x['district_name'],x['tehsil_name'],ucd(x['district_name'],x['uc_name']),x['col_surveyor_name'].strip(),x['designation_title'],ty,int(n(x['g1_dayofwork']))); g[k]+=1
    return [dict(r=rnd,d=k[0],t=k[1],u=k[2],mn=k[3],dg=k[4],ty=k[5],y=k[6],n=v) for k,v in sorted(g.items())]
def icai_rows(rows,ucd,rnd):
    out=[]
    for x in rows:
        i=[]
        if x['g1_Comp_tm_hhform']=='0': i.append('form')
        if x['is_finger_marker']=='0': i.append('fm')
        if x['is_microplan_u_copy']=='0': i.append('mp')
        if x['is_vacc_carrier']=='0': i.append('carrier')
        if x['is_opv_vials']=='0': i.append('vials')
        if x['is_coldchain_within_vacc_cntr']=='0': i.append('cold')
        if x['g_name_match']=='0': i.append('name')
        if x['g_ipc_team']=='0': i.append('ipc')
        if i: out.append(dict(r=rnd,d=x['district_name'],t=x['tehsil_name'],u=ucd(x['district_name'],x['uc_name']),y=int(n(x['g1_Cday'])),mn=x['surveyor_name'].strip(),dg=x['designation_title'],an=x['g1_supv_name'].strip(),i=i))
    return out
TKEYS=[('away','g2_T_chiledAwayHome'),('afp','g2_T_rmAFP'),('marker','g2_T_markerUsed'),('cfm','g2_T_CfMarked'),('rmiss','g1_T_recordedMissed'),('sheet','g1_t_sheet_accurate'),('vacc','g2_T_childVaccinatedToday'),('doses','g1_matched_admin_team')]
def icti_rows(rows,ucd,rnd):
    out=[]
    for x in rows:
        i=[k for k,c in TKEYS if x[c]=='0']
        if i: out.append(dict(r=rnd,d=x['district_name'],t=x['tehsil_name'],u=ucd(x['district_name'],x['uc_name']),y=int(n(x['g1_day'])),mn=x['surveyor_name'].strip(),dg=x['designation_title'],an=x['g1_aic_name'].strip(),tn=int(n(x['g1_team_no'])),i=i))
    return out

def icma_rows(rows,aicc,ucdisp,teh_of,rnd):
    # aicc: list of {k,d,t,u,n}; rows raw ICM; returns icma rows for all UCs
    by=collections.defaultdict(list)
    for x in rows: by[(x['district_name'],re.sub(r'[^A-Z0-9]','',x['uc_name'].upper()))].append(x)
    out=[]
    for a in aicc:
        d=a['d'];key=(d,a['k'].split('|')[1]);v=by.get(key,[])
        tot=a['n'];mon=sorted({int(n(x['aic_number'])) for x in v if x['aic_number'].strip() not in('','0')})
        mon=[m for m in mon if 1<=m<=tot]
        out.append(dict(r=rnd,k=a['k'],d=d,t=a['t'],u=a['u'],tot=tot,assessed=1 if v else 0,mon=len(mon),miss=[m for m in range(1,tot+1) if m not in mon] if v else [],bad=0))
    return out

def icmp_rows(rows,ucd,rnd):
    cs=clusters(rows);out=[]
    for u,v in cs.items():
        ch=sum(n(y['child_0_59']) for y in v);va=sum(n(y['child_0_59_vac']) for y in v);lat=n(v[0]['latitude']);lon=n(v[0]['longitude'])
        if not ch or not lat or not lon: continue
        d=v[0]['district_name']
        out.append(dict(r=rnd,d=d,k=d+'|'+re.sub(r'[^A-Z0-9]','',v[0]['uc_name'].upper()),u=ucd(d,v[0]['uc_name']),y=int(n(v[0]['g1_dayofwork'])),x=round(464.333156*lon+0.000569161*lat-32436.3316,1),yy=round(0.00416047768*lon-556.345654*lat+18942.1545,1),rc=round(va/ch,3)))
    return out

TEAMK={'female':'g1_team_composition_female','adult':'g1_team_composition_adult','local':'g1_team_composition_local','govt':'g1_team_composition_government','names':'g1_NamesMP_match','trained':'g1_T_memTrained','vvm':'g1_opv_dry_valid_vvm','dry':'g1_opv_dry_dry','intact':'g1_opv_dry_intact','recap':'g1_opv_dry_re_capped','sheet':'g1_t_sheet_accurate','rmiss':'g1_T_recordedMissed','map':'g1_T_mapAvailable','work':'g1_Tworkload','marker':'g2_T_markerUsed','qmark':'g1_quality_marker','cfm':'g2_T_CfMarked','away':'g2_T_chiledAwayHome','vacc':'g2_T_childVaccinatedToday','proc':'proper_vaccination_process','doses':'g1_matched_admin_team','afp':'g2_T_rmAFP','tvita':'g1_vitamin_a'}
AICK={'carrier':'is_vacc_carrier','vials':'is_opv_vials','marker':'is_finger_marker','cold':'is_coldchain_within_vacc_cntr','mp':'is_microplan_u_copy','vita':'is_vit_a_and_scissors','name':'g_name_match','form':'g1_Comp_tm_hhform','sup':'g1_sup_suprvsn','ipc':'g_ipc_team'}
def mt_rows(rows,rnd,kind):
    K=TEAMK if kind=='team' else AICK; dayc='g1_day' if kind=='team' else 'g1_Cday'
    g=collections.defaultdict(list);out=[]
    for x in rows: g[(x['district_name'],x['tehsil_name'],int(n(x[dayc])))].append(x)
    for (d,t,y),v in sorted(g.items()):
        for k,c in K.items():
            if kind=='aic' and k=='ipc': a=[x for x in v if x[c]!='']; ok=sum(1 for x in a if n(x[c])>=1)
            elif kind=='aic' and k in('vita','sup'): a=[x for x in v if x[c]!='']; ok=sum(1 for x in a if x[c]=='1')
            else: a=[x for x in v if x[c] in('0','1')]; ok=sum(1 for x in a if x[c]=='1')
            if a: out.append(dict(r=rnd,s=kind,d=d,t=t,y=y,i=k,n=ok,m=len(a)))
        if kind=='team' and any('cold_chain' in x for x in v):
            a=[x for x in v if x.get('cold_chain','')!='']
            for k,key in (('cc_carrier','NEOC approved'),('cc_lid','Lid and seal'),('cc_water','No water')):
                if a: out.append(dict(r=rnd,s=kind,d=d,t=t,y=y,i=k,n=sum(1 for x in a if key in x['cold_chain']),m=len(a)))
    return out
def icmf_rows(rows,ucd,rnd):
    g=collections.defaultdict(list);out=[]
    for x in rows: g[(x['district_name'],x['tehsil_name'],x['uc_name'],int(n(x['g1_dayofwork'])),x['col_surveyor_name'].strip(),x['designation_title'],x['g1_aic_name'].strip(),x['g1_team_no'])].append(x)
    for (d,t,u,y,mn,dg,an,tn),v in sorted(g.items()):
        ff=sum(n(x['notv_fm']) for x in v)
        if ff>0: out.append(dict(r=rnd,d=d,t=t,u=ucd(d,u),y=y,mn=mn,dg=dg,an=an,tn=int(n(tn)),ff=ff))
    return out
