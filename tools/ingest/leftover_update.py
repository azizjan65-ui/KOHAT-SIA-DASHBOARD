"""Update leftover-area fields (lor recorded, loc covered, lo still leftover) of one round's DATA.uc rows in index.html.
usage: leftover_update.py "NID Dec 2026" <Export_tbl_leftover_23_area csv> [index.html]
Run it AFTER cov_update.py (which resets these fields to 0)."""
import sys,csv,json,collections,os
rnd,src=sys.argv[1],sys.argv[2]; idx=sys.argv[3] if len(sys.argv)>3 else os.path.join(os.path.dirname(__file__),'..','..','index.html')
f=lambda x:float(x or 0)
rc=['bycots_recorded','security_na_recorded','security_aval_noteam_recorded','security_other_recorded','snow_bound_recorded','other_recorded','postpone_recorded']
cc=[c.replace('recorded','covered') for c in rc]
r=[x for x in csv.DictReader(open(src,encoding='utf-8-sig')) if x.get('district') and x.get('UC_name') not in('NULL','',None)]
g=collections.defaultdict(lambda:[0.0,0.0,0.0])
for x in r:
    k=(x['district'].strip().upper(),x['UC_name'].strip().upper()); g[k][0]+=sum(f(x[c]) for c in rc); g[k][1]+=sum(f(x[c]) for c in cc); g[k][2]+=sum(max(f(x[a])-f(x[b]),0) for a,b in zip(rc,cc))
raw=open(idx,encoding='utf8').read(); i=raw.index('const DATA=')+11
D,e=json.JSONDecoder().raw_decode(raw[i:]); n=0
for u in D['uc']:
    if u['r']!=rnd: continue
    a=g.get((u['d'].upper(),u['u'].upper()),(0.0,0.0,0.0)); u['lor']=a[0]; u['loc']=a[1]; u['lo']=a[2]
    if a[0]: n+=1
missing=[k for k in g if not any(u['r']==rnd and (u['d'].upper(),u['u'].upper())==k for u in D['uc'])]
open(idx,'w',encoding='utf8').write(raw[:i]+json.dumps(D,separators=(',',':'),ensure_ascii=False)+raw[i+e:])
print('UCs with leftover',n,'unmatched',missing)
