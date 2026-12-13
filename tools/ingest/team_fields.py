"""Re-generate DATA.mt team rows (incl. cold chain x3, Vitamin-A, AFP&RI) for rounds from their ICM Team Monitoring CSVs.
usage: team_fields.py "<round>=<csv>" ...   (run from repo root)"""
import sys,json,csv
sys.path.insert(0,'/home/claude'); sys.path.insert(0,'tools/ingest')
from icmtab import mt_rows
s=open('index.html').read(); i=s.index('const DATA=')+11
D,end=json.JSONDecoder().raw_decode(s[i:])
for a in sys.argv[1:]:
    rnd,f=a.split('=',1)
    rows=list(csv.DictReader(open(f,encoding='utf-8-sig')))
    new=mt_rows(rows,rnd,'team')
    D['mt']=[x for x in D['mt'] if not (x['r']==rnd and x['s']=='team')]+new
    print(rnd,len(rows),'rows ->',len(new),'mt rows', sorted({x['i'] for x in new}))
open('index.html','w').write(s[:i]+json.dumps(D,separators=(',',':'),ensure_ascii=False)+s[i+end:])
