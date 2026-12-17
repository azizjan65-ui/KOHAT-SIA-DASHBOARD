"""Build DATA.afp (AFP cases reported per UC and day) for one round.
usage: afp_update.py "NID Dec 2026" <controlroom csv> [<catchup csv>] [<aftercatchup csv>]
a = [Day 1, Day 2, Day 3, Day 4 or later, Catch-up day, After catch-up]. Campaign days: control room 'Weakness'; catch-up: 'AFP_CaseRpt' (latest submission per UC and catch-up day).
Rows are kept only for UCs with at least one case; the round's old rows are replaced."""
import sys,csv,json,re,collections,os
rnd=sys.argv[1]; idx=os.path.join(os.path.dirname(__file__),'..','..','index.html')
norm=lambda s:re.sub(r'[^A-Z0-9]','',(s or '').upper()); f=lambda x:float(x or 0)
KOH=('HANGU','KARAK','KOHAT','KURRAM','ORAKZAI')
rd=lambda p:[x for x in csv.DictReader(open(p,encoding='utf-8-sig')) if x.get('District') in KOH and x.get('UC')]
a=collections.defaultdict(lambda:[0]*6)
last={}
for x in rd(sys.argv[2]):                      # control room: latest per UC+day
    k=(x['District']+'|'+norm(x['UC']),int(f(x['Cday'])))
    if k not in last or x['TimeStamp']>=last[k]['TimeStamp']: last[k]=x
for (k,d),x in last.items(): a[k][min(d,4)-1]+=int(f(x['Weakness']))
if len(sys.argv)>3:
    last={}
    for x in rd(sys.argv[3]):
        k=(x['District']+'|'+norm(x['UC']),x['Cday'])
        if k not in last or x['TimeStamp']>=last[k]['TimeStamp']: last[k]=x
    for (k,_),x in last.items(): a[k][4]+=int(f(x['AFP_CaseRpt']))
if len(sys.argv)>4:
    last={}
    for x in rd(sys.argv[4]):
        k=(x['District']+'|'+norm(x['UC']),x.get('Cday') or x.get('cday'))
        if k not in last or x['TimeStamp']>=last[k]['TimeStamp']: last[k]=x
    for (k,_),x in last.items(): a[k][5]+=int(f(x.get('AFP_CaseRpt') or x.get('AfterCatchupAFP') or x.get('ac_afp_case_rpt')))
raw=open(idx,encoding='utf8').read(); i=raw.index('const DATA=')+11
D,e=json.JSONDecoder().raw_decode(raw[i:])
U={u['k']:u for u in D['uc'] if u['r']==rnd}
D['afp']=[x for x in D['afp'] if x['r']!=rnd]; n=0
for k,v in a.items():
    if not sum(v): continue
    if k not in U: print('unmatched',k); continue
    u=U[k]; D['afp'].append({'r':rnd,'k':k,'d':u['d'],'t':u['t'],'u':u['u'],'a':v}); n+=1
open(idx,'w',encoding='utf8').write(raw[:i]+json.dumps(D,separators=(',',':'),ensure_ascii=False)+raw[i+e:])
print('UCs with AFP',n,'days',[sum(x['a'][j] for x in D['afp'] if x['r']==rnd) for j in range(6)])
