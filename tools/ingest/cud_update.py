import csv,json,re,sys
norm=lambda s:re.sub(r'[^A-Z0-9]','',(s or '').upper()); f=lambda x:float(x or 0)
rnd,src=sys.argv[1],sys.argv[2]; p='index.html'
s=open(p,encoding='utf8').read(); i=s.index('const DATA=')+11
D,e=json.JSONDecoder().raw_decode(s[i:])
rows=[x for x in csv.DictReader(open(src,encoding='utf-8-sig')) if x.get('District') and x.get('UC')]
last={}
for x in rows:
    k=(x['District']+'|'+norm(x['UC']),x['Cday'])
    if k not in last or x['TimeStamp']>=last[k]['TimeStamp']: last[k]=x
U={u['k']:u for u in D['uc'] if u['r']==rnd}
out=[o for o in D.get('cud',[]) if o['r']!=rnd]
for (k,cd),x in sorted(last.items()):
    u=U.get(k)
    if u: out.append(dict(r=rnd,k=k,d=u['d'],t=u['t'],u=u['u'],y=int(f(cd)),na=f(x['CCovNA059']),rf=f(x['CCovRef059']),ts=x['TimeStamp'][:16]))
D['cud']=out; print(len(out))
open(p,'w',encoding='utf8').write(s[:i]+json.dumps(D,separators=(',',':'),ensure_ascii=False)+s[i+e:])
