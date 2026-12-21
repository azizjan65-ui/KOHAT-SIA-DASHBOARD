"""Add UNRECORDED coverage (children vaccinated who were not on the recorded-missed list) into total coverage cv of one round.
usage: unrec_update.py "NID Dec 2026" <Export_tbl_catchup csv> [<Export_tbl_aftercatchup csv>] [index.html]
Catch-up file column UnRecorded_Cov, after-catch-up file column UnRecCov: latest submission per UC and day, summed per UC.
Stored per UC as u['ucv']; cv = cv - old ucv + new ucv, so it can be re-run safely. It does NOT change cm/stna/stref/sm (those are recorded missed children only).
Run AFTER catchup_update.py (which rebuilds cv without ucv)."""
import sys,csv,json,re,collections,os
rnd,cu=sys.argv[1],sys.argv[2]; af=sys.argv[3] if len(sys.argv)>3 and sys.argv[3].lower().endswith('.csv') else None
idx=[a for a in sys.argv[3:] if a.lower().endswith('.html')]; idx=idx[0] if idx else os.path.join(os.path.dirname(__file__),'..','..','index.html')
norm=lambda s:re.sub(r'[^A-Z0-9]','',(s or '').upper()); f=lambda x:float(x or 0)
g=collections.defaultdict(float)
def load(path,col):
    last={}
    for x in csv.DictReader(open(path,encoding='utf-8-sig')):
        if not (x.get('District') and x.get('UC')): continue
        k=(x['District']+'|'+norm(x['UC']),x.get('Cday') or x.get('cday'))
        if k not in last or x['TimeStamp']>=last[k]['TimeStamp']: last[k]=x
    for (k,_),x in last.items(): g[k]+=f(x.get(col))
load(cu,'UnRecorded_Cov')
if af: load(af,'UnRecCov')
raw=open(idx,encoding='utf8').read(); i=raw.index('const DATA=')+11
D,e=json.JSONDecoder().raw_decode(raw[i:]); n=0; tot=0
for u in D['uc']:
    if u['r']!=rnd or u.get('cv') is None: continue
    new=g.get(u['k'],0.0); old=u.get('ucv') or 0.0
    u['cv']=u['cv']-old+new; u['ucv']=new; n+=1; tot+=new
miss=[k for k in g if not any(u['r']==rnd and u['k']==k for u in D['uc'])and k.split('|')[0] in('HANGU','KARAK','KOHAT','KURRAM','ORAKZAI')]
open(idx,'w',encoding='utf8').write(raw[:i]+json.dumps(D,separators=(',',':'),ensure_ascii=False)+raw[i+e:])
print(rnd,'UCs',n,'unrecorded covered added',tot,'unmatched',miss[:5])
