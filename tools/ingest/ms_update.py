"""Load a market survey export (post-campaign) into DATA.ms of index.html, replacing any rows of that campaign.
usage: ms_update.py "NID Dec 2026" "<Martek Survey csv>" [index.html]   (rows with is_archive=1 are skipped; survey rows of other districts than the 5 are skipped)"""
import sys,csv,json,os
rnd,src=sys.argv[1],sys.argv[2]; idx=sys.argv[3] if len(sys.argv)>3 else os.path.join(os.path.dirname(__file__),'..','..','index.html')
KOH=('HANGU','KARAK','KOHAT','KURRAM','ORAKZAI'); f=lambda x:float(x) if str(x or '').strip() not in('','NULL') else 0.0
raw=open(idx,encoding='utf8').read(); i=raw.index('const DATA=')+11
D,e=json.JSONDecoder().raw_decode(raw[i:])
new=[]
for x in csv.DictReader(open(src,encoding='utf-8-sig')):
    if x['district_name'].strip().upper() not in KOH or str(x.get('is_archive') or '0').strip() not in('0',''): continue
    new.append({'Campaign':rnd,'District':x['district_name'].strip().upper(),'Tehsil':x['tehsil_name'].strip().upper(),'uc':x['uc_name'].strip().upper(),'location_type':x['location_type'].strip(),
      'child_0_59_checked':f(x['child_0_59_checked']),'child_0_59_marked':f(x['child_0_59_marked']),'total_missed':int(f(x['total_missed'])),'team_not_visited':int(f(x['team_not_visited'])),
      'team_missed_child':int(f(x['team_missed_child'])),'child_away':int(f(x['child_away'])),'refusal':int(f(x['refusal'])),'other':int(f(x['other']))})
D['ms']=[r for r in D['ms'] if r['Campaign']!=rnd]+new
open(idx,'w',encoding='utf8').write(raw[:i]+json.dumps(D,separators=(',',':'),ensure_ascii=False)+raw[i+e:])
print(rnd,'rows',len(new),'checked',sum(r['child_0_59_checked'] for r in new),'missed',sum(r['total_missed'] for r in new))
