"""Load an LQAS export (HTML .xls from the LQAS portal) for one round into index.html DATA.uc (lq, lm, l1..l6).
usage: python3 tools/ingest/lqas_update.py "NID Dec 2026" <LQAS file.xls> [index.html]   (run from repo root)
One lot per sampled UC. Lot result: Pass/High -> Pass, Intermediate/Medium -> Intermediate, Fail/Low -> Fail.
Reasons: l1 child away, l2 refused, l3 team missed child, l4 team did not visit, l5 newborn, l6 newly arrived/migrant;
lm = total missed children (Grand Total; blank = 0). The footer total row is skipped. UCs not in the file are set to None."""
import sys,json,re,pandas as pd
RN,f=sys.argv[1:3];p=sys.argv[3] if len(sys.argv)>3 else 'index.html'
df=pd.read_html(f,header=[0,1])[0];df.columns=[b if a!=b else a for a,b in df.columns]
df=df[df['District'].notna()&df['UC'].notna()]
norm=lambda t:re.sub(r'[^A-Z0-9]','',str(t).upper())
LQ={'PASS/HIGH':'Pass','INTERMEDIATE/MEDIUM':'Intermediate','FAIL/LOW':'Fail'}
s=open(p,encoding='utf-8').read();i=s.find('const DATA=')+11;D,e=json.JSONDecoder().raw_decode(s[i:])
rows=[x for x in D['uc'] if x['r']==RN];idx={(x['d'],norm(x['u'])):x for x in rows}
for x in rows:
    for k in('lq','lm','l1','l2','l3','l4','l5','l6'):x[k]=None
n=lambda v:0.0 if pd.isna(v) else float(v);miss=[]
for _,r in df.iterrows():
    x=idx.get((str(r['District']).upper(),norm(r['UC'])))
    if not x:miss.append((r['District'],r['UC']));continue
    x['lq']=LQ[str(r['Lot Result']).strip().upper()]
    for k,c in zip(('l1','l2','l3','l4','l5','l6'),('Child Away','Refused','Team Missed Child','Team Did Not Visit','Newborn','Newly Arrived/Migrant')):x[k]=n(r[c])
    x['lm']=n(r['Grand Total'])
print('matched',sum(1 for x in rows if x['lq']),'of',len(df),'unmatched',miss)
open(p,'w',encoding='utf-8').write(s[:i]+json.dumps(D,separators=(',',':'),ensure_ascii=False)+s[i+e:])
