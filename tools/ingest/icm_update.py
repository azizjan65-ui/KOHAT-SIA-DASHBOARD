"""Load raw ICM files for one round into index.html DATA.
usage: python3 tools/ingest/icm_update.py "NID Dec 2026" <icm.csv> <catchup.csv> <team.csv> <aic.csv>   (run from repo root)
Rows are validated against SNID Nov 2026 (formulas in icmtab.py). Not covered: icmg, icmgu (GPS gap grid)."""
import sys,json,re,os,collections
sys.path.insert(0,os.path.dirname(__file__))
from icmtab import *
import csv
RN,fi,fc,ft,fa=sys.argv[1:6]
rd=lambda f:[x for x in csv.DictReader(open(f,encoding='utf-8-sig')) if (x.get('is_archive') or '0').strip() not in ('1','TRUE','True','true')]  # archived clusters/records are excluded from the analysis
icm=[x for x in rd(fi)];cu=rd(fc);tm=rd(ft);aic=rd(fa)
p='index.html';s=open(p,encoding='utf-8').read();i=s.find('const DATA=')+11;D,e=json.JSONDecoder().raw_decode(s[i:])
norm=lambda t:re.sub(r'[^A-Z0-9]','',t.upper())
UCD={(x['d'],norm(x['u'])):x['u'] for x in D['uc']}
ucd=lambda d,u:UCD.get((d,norm(u)),u.title())
def put(k,rows):
    D[k]=[x for x in D[k] if x.get('r')!=RN]+rows; print(k,len(rows))
tm1=[x for x in tm if x['g1_day']=='1' or True]
put('icm',icm_rows(icm,RN));put('icmc',icmc_rows(icm,RN));put('icmn',icmn_rows(icm,ucd,RN));D.setdefault('icmf',[]);put('icmf',icmf_rows(icm,ucd,RN))
put('cup',cup_rows(cu,RN));put('icz',icz_rows(cu,RN));put('iczu',iczu_rows(cu,ucd,RN))
put('icai',icai_rows(aic,ucd,RN));put('icti',icti_rows(tm,ucd,RN))
ac=[x for x in D['aicc'] if x['r']==RN]
put('icmp',icmp_rows(icm,ucd,RN))
put('icma',icma_rows(icm,ac,None,None,RN))
# UC rows (ICM fields only; coverage fields stay null until coverage data is loaded)
ucrows=[x for x in D['uc'] if x['r']==RN]
if True:
    base=[x for x in D['uc'] if x['r']=='SNID Nov 2026']
    byu=collections.defaultdict(list)
    for x in icm: byu[x['district_name']+'|'+norm(x['uc_name'])].append(x)
    new=[]
    for b in base:
        v=byu.get(b['k'],[]);o={k:(b[k] if k in('k','d','t','u') else None) for k in b};o['r']=RN
        if v:
            st=icm_stats(v);cs=[cl_stats(c) for c in clusters(v).values()]
            o.update(is_=None)
            o['is']=st['ch'];o['iv']=st['vac'];o['rc']=round(st['vac']/st['ch'],2) if st['ch'] else None;o['nt']=st['nt'];o['tv']=st['tv'];o['ma']=sum(c['ma'] for c in cs);o['pa']=sum(c['pa'] for c in cs);o['fs']=round(st['fm']/st['seen'],4) if st['seen'] else None
            o.pop('is_',None)
        else: o['ma']=0;o['pa']=0
        new.append(o)
    if not ucrows: D['uc']=D['uc']+new
    else:
        nk={x['k']:x for x in new}
        for r_ in ucrows:
            n_=nk.get(r_['k'])
            if n_:
                for f_ in ('is','iv','rc','nt','tv','ma','pa','fs'): r_[f_]=n_.get(f_)
    print('uc',len(new))
# monitoring aggregates used by the AIC monitoring / ICM team monitoring pages
D['mt']=[x for x in D['mt'] if x['r']!=RN]+mt_rows(tm,RN,'team')+mt_rows(aic,RN,'aic');print('mt')
# monitoring summaries
T=[('Female member','g1_team_composition_female'),('Adult members','g1_team_composition_adult'),('Names match micro plan','g1_NamesMP_match'),('Members trained','g1_T_memTrained'),('VVM valid','g1_opv_dry_valid_vvm'),('Recorded missed children','g1_T_recordedMissed'),('Map available','g1_T_mapAvailable'),('Marker used','g2_T_markerUsed'),('Child finger-marked','g2_T_CfMarked'),('Workload as planned','g1_Tworkload')]
A=[('AIC supervised teams','g1_sup_suprvsn'),('Team HH form complete','g1_Comp_tm_hhform'),('Vaccine carrier','is_vacc_carrier'),('OPV vials','is_opv_vials'),('Finger marker','is_finger_marker'),('Cold chain','is_coldchain_within_vacc_cntr'),('Micro plan copy','is_microplan_u_copy')]
mon=[x for x in D['mon'] if not(x['Round']==RN and x['Source'] in('Team monitoring','AIC monitoring'))]
for src,rows,ind in (('Team monitoring',tm,T),('AIC monitoring',aic,A)):
    for nm,c in ind:
        tot=ok=0
        for d in sorted({x['district_name'] for x in rows}):
            a_=[x for x in rows if x['district_name']==d and x[c] in('0','1')]
            if not a_: continue
            k_=sum(1 for x in a_ if x[c]=='1');tot+=len(a_);ok+=k_
            mon.append(dict(Round=RN,Source=src,Indicator=nm,District=d,Pct=round(k_/len(a_),4),N=len(a_)))
        if tot: mon.append(dict(Round=RN,Source=src,Indicator=nm,District='DIVISION',Pct=round(ok/tot,4),N=tot))
D['mon']=mon
s=s[:i]+json.dumps(D,separators=(',',':'),ensure_ascii=False)+s[i+e:]
open(p,'w',encoding='utf-8').write(s);print('written')
