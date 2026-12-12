import csv,glob,collections,re
def load(g):
    return list(csv.DictReader(open(glob.glob(g)[0],encoding='utf-8-sig')))
def n(v):
    try: return float(v)
    except: return 0.0
def icm_stats(rows):
    c=len({x['unique_id'] for x in rows}); ch=sum(n(x['child_0_59']) for x in rows); va=sum(n(x['child_0_59_vac']) for x in rows)
    seen=sum(n(x['total_seen']) for x in rows); fm=sum(n(x['total_finger_mark']) for x in rows)
    return dict(cl=c,ch=ch,vac=va,miss=ch-va,seen=seen,fm=fm,nt=sum(n(x['team_miss_house']) for x in rows),tv=sum(n(x['team_miss_child']) for x in rows),
      ffm=sum(n(x['notv_fm']) for x in rows),na=sum(n(x['child_away']) for x in rows),ref=sum(n(x['refusal']) for x in rows))
