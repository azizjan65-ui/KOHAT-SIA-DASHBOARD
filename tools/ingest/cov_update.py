"""Load Day-1 control-room coverage of the current campaign into DATA.uc and DATA.day (index.html).
Usage: python3 tools/ingest/cov_update.py "NID Dec 2026" "<Export_tbl_controlroom ... .csv>"
Only UCs that appear in the file get coverage fields (partial files are fine). Daily target = campaign target (NEAP hh) / 3.
Validated against SNID Nov: HH059 = coverage, CovNA+CovRef = same-day missed, CovMob = MMP, OutofH059 = streets, Transit059, FixSite059."""
import sys,os,csv,json,re,collections
ROOT=os.path.abspath(os.path.join(os.path.dirname(__file__),'..','..'))
RN,F=sys.argv[1],sys.argv[2]
norm=lambda s:re.sub(r'[^A-Z0-9]','',(s or '').upper())
def n(x):
    try: return float(x)
    except: return 0.0
KOH=('HANGU','KARAK','KOHAT','KURRAM','ORAKZAI')
p=os.path.join(ROOT,'index.html');s=open(p,encoding='utf-8').read();i=s.find('const DATA=')+11
D,j=json.JSONDecoder().raw_decode(s[i:]);assert json.dumps(D,separators=(',',':'),ensure_ascii=False)==s[i:i+j]
rows=[x for x in csv.DictReader(open(F,encoding='utf-8-sig')) if x['District'] in KOH and x['Cday']]
prof={x['k']:x for x in D['prof'] if x['r']==RN}
U={x['k']:x for x in D['uc'] if x['r']==RN}
agg=collections.defaultdict(lambda:collections.defaultdict(float))
for x in rows:
    k=x['District']+'|'+norm(x['UC'])
    if k not in U: print('unmatched',k); continue
    for c in ('HH059','CovNA059','CovRef059','RecNA059','RecRef059','HHPlan','HHvisit','VaccinatedSchool','FixSite059','CovMob','ZeroRt','Guests','Transit059','OutofH059','UC_fixed_target'): agg[(k,int(n(x['Cday'])))][c]+=n(x[c])
# UC rows: cumulative over reported days (before catch-up)
per=collections.defaultdict(lambda:collections.defaultdict(float))
for (k,dy),v in agg.items():
    for c,t in v.items(): per[k][c]+=t
for k,v in per.items():
    u=U[k]; rn,rr,cn,cf=v['RecNA059'],v['RecRef059'],v['CovNA059'],v['CovRef059']
    days=len({dy for (kk,dy) in agg if kk==k})
    u.update(tg=float(prof[k]['hh']),pl=int(v['HHPlan']),hv=int(v['HHvisit']),rn=rn,rr=rr,rm=rn+rr,cn=cn,cf=cf,sdc=cn+cf,cm=cn+cf,sm=rn+rr-cn-cf,
      sd=(cn+cf)/(rn+rr) if rn+rr else None,cv=v['HH059']+cn+cf,sc=v['VaccinatedSchool'],fx=v['FixSite059'],mb=v['CovMob'],zd=int(v['ZeroRt']),gs=v['Guests'],
      stna=rn-cn,stref=rr-cf,nodata=None)
# per-day UC patches (DATA.dp) used by the Day-N views: day target = campaign target / 3
for kk in [x for x in D['dp'][str(1)] if x.startswith(RN+'|')]: del D['dp']['1'][kk]
for (k,dy),v in agg.items():
    if dy>3: continue
    rn,rr,cn,cf=v['RecNA059'],v['RecRef059'],v['CovNA059'],v['CovRef059']
    D['dp'][str(dy)][RN+'|'+k]=dict(tg=round(float(prof[k]['hh'])/3,1),cv=v['HH059']+cn+cf,rm=rn+rr,cm=cn+cf,sm=rn+rr-cn-cf,sd=round((cn+cf)/(rn+rr),3) if rn+rr else None,rn=rn,rr=rr,cn=cn,cf=cf,sdc=cn+cf,
        gs=v['Guests'],sc=v['VaccinatedSchool'],fx=v['FixSite059'],tr=v['Transit059'],mb=v['CovMob'],zd=v['ZeroRt'],st=0.0,stna=rn-cn,stref=rr-cf,lo=0.0,lor=0.0,loc=0.0,pl=int(v['HHPlan']),hv=int(v['HHvisit']))
# day rows (district level)
D['day']=[x for x in D['day'] if x['Round']!=RN]
dd=collections.defaultdict(lambda:collections.defaultdict(float))
for x in rows:
    for c,f in (('Target','UC_fixed_target'),('Main','HH059'),('RecNA','RecNA059'),('RecRef','RecRef059'),('CovNA','CovNA059'),('CovRef','CovRef059'),('Guests','Guests'),('School','VaccinatedSchool')): dd[(x['District'],int(n(x['Cday'])))][c]+=n(x[f])
for (d,dy),v in sorted(dd.items()): D['day'].append(dict(District=d,Cday=dy,**{k:int(t) for k,t in v.items()},Round=RN))
open(p,'w',encoding='utf-8').write(s[:i]+json.dumps(D,separators=(',',':'),ensure_ascii=False)+s[i+j:])
print('UCs loaded',len(per),'by district',collections.Counter(k.split('|')[0] for k in per),'day rows',len(dd))
