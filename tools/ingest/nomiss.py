"""Regenerate DATA.icnm (clusters with no missed children) for every campaign.
usage: python3 tools/ingest/nomiss.py "<round>=<icm csv>" ...   (writes index.html)
A cluster has no missed children when every child checked on recall was vaccinated and every child seen carried a finger mark.
Rows are grouped by district, tehsil, UC, day, monitor and designation; c = 'UCMO' or 'Other'."""
import sys,csv,json,re,collections
DI=('HANGU','KARAK','KOHAT','KURRAM','ORAKZAI')
norm=lambda s:re.sub(r'[^A-Z0-9]','',(s or '').upper())
def n(v):
    try: return float(v)
    except: return 0.0
p='index.html'; s=open(p,encoding='utf-8').read(); i=s.index('const DATA=')+11
D,e=json.JSONDecoder().raw_decode(s[i:])
disp={}
for x in D['uc']: disp[(x['d'],norm(x['u']))]=(x['u'],x['t'])
out=[]
for arg in sys.argv[1:]:
    rnd,f=arg.split('=',1)
    byc=collections.defaultdict(list)
    for x in csv.DictReader(open(f,encoding='utf-8-sig')):
        if x['district_name'] in DI: byc[x['unique_id']].append(x)
    agg=collections.OrderedDict()
    for u,v in byc.items():
        h=v[0]
        try: y=int(float(h['g1_dayofwork']))
        except: continue
        d=h['district_name']; un,tn=disp.get((d,norm(h['uc_name'])),(h['uc_name'].title(),h['tehsil_name'].title()))
        ch=sum(n(x['child_0_59']) for x in v); va=sum(n(x['child_0_59_vac']) for x in v)
        se=sum(n(x['total_seen']) for x in v); fm=sum(n(x['total_finger_mark']) for x in v)
        ok=1 if (ch-va==0 and se==fm) else 0
        dg=h['designation_title'].strip(); mn=h['col_surveyor_name'].strip()
        k=(d,tn,un,y,mn,dg); a=agg.setdefault(k,dict(r=rnd,d=d,t=tn,u=un,y=y,mn=mn,dg=dg,c='UCMO' if dg=='UCMO' else 'Other',cl=0,nm=0))
        a['cl']+=1; a['nm']+=ok
    out+=list(agg.values()); print(rnd,len(agg),'rows',sum(a['cl'] for a in agg.values()),'clusters',sum(a['nm'] for a in agg.values()),'no-missed')
D['icnm']=out
open(p,'w',encoding='utf-8').write(s[:i]+json.dumps(D,separators=(',',':'),ensure_ascii=False)+s[i+e:])
