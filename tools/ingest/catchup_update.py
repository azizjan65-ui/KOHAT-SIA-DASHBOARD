"""Add catch-up coverage (Export_tbl_catchup) to the current round's DATA.uc rows: cm covered missed (same-day + catch-up), stna/stref/sm still missed.
usage: catchup_update.py "NID Dec 2026" <Export_tbl_catchup csv> [index.html]   -- run AFTER cov_update.py and leftover_update.py (cov_update sets cm=cn+cf and cv=HH+cn+cf; this adds catch-up and leftover covered into cv)."""
import sys,csv,json,re,collections,os
rnd,src=sys.argv[1],sys.argv[2]; idx=sys.argv[3] if len(sys.argv)>3 else os.path.join(os.path.dirname(__file__),'..','..','index.html')
norm=lambda s:re.sub(r'[^A-Z0-9]','',(s or '').upper()); f=lambda x:float(x or 0)
rows=[x for x in csv.DictReader(open(src,encoding='utf-8-sig')) if x.get('District') and x.get('UC')]
last={}
for x in rows:   # one submission per UC and catch-up day: the latest
    k=(x['District']+'|'+norm(x['UC']),x['Cday']); 
    if k not in last or x['TimeStamp']>=last[k]['TimeStamp']: last[k]=x
g=collections.defaultdict(lambda:[0.0,0.0])
for (k,_),x in last.items(): g[k][0]+=f(x['CCovNA059']); g[k][1]+=f(x['CCovRef059'])
ac=collections.defaultdict(lambda:[0.0,0.0]); AF=os.environ.get('AFTERCATCHUP')   # optional: Export_tbl_aftercatchup csv, counted into total coverage and removed from still missed
if AF:
    last2={}
    for x in csv.DictReader(open(AF,encoding='utf-8-sig')):
        if not (x.get('District') and x.get('UC')): continue
        k=(x['District']+'|'+norm(x['UC']),x.get('cday') or x.get('Cday'))
        if k not in last2 or x['TimeStamp']>=last2[k]['TimeStamp']: last2[k]=x
    for (k,_),x in last2.items(): ac[k][0]+=f(x['ACCovNA059']); ac[k][1]+=f(x['ACCovRef059'])
raw=open(idx,encoding='utf8').read(); i=raw.index('const DATA=')+11
D,e=json.JSONDecoder().raw_decode(raw[i:]); n=0
for u in D['uc']:
    if u['r']!=rnd or u['k'] not in g or u.get('rn') is None: continue
    a,b=g[u['k']]; a2,b2=ac[u['k']] if u['k'] in ac else (0.0,0.0); a+=a2; b+=b2
    u['cm']=u['cn']+u['cf']+a; u['cm']+=b
    u['cv']=(u['cv'] or 0)+a+b+(u.get('loc') or 0)   # total coverage = control room + catch-up + leftover covered (cov_update sets cv fresh each run)
    u['stna']=u['rn']-u['cn']-a; u['stref']=u['rr']-u['cf']-b; u['sm']=u['stna']+u['stref']; n+=1
open(idx,'w',encoding='utf8').write(raw[:i]+json.dumps(D,separators=(',',':'),ensure_ascii=False)+raw[i+e:])
print('UCs updated',n,'catch-up covered',sum(v[0]+v[1] for v in g.values()))
