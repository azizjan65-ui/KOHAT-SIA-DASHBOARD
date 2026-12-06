"""Extract the numbers for the Divisional Task Force deck from the live dashboard.
Usage:  python3 tools/dtf/extract.py   (run from the repo root; writes tools/dtf/dtf_data.json)
It opens a temporary copy of index.html in headless Chromium with a few internals exposed, so every
number is the same one the dashboard shows. Needs: playwright (chromium).
"""
import json, os, sys, threading, http.server, socketserver, functools
ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..'))
CAMPAIGN = os.environ.get('DTF_CAMPAIGN', 'NID Dec 2026')            # upcoming campaign (pre-campaign status)
LAST2 = os.environ.get('DTF_LAST2', 'SNID Sep 2026,SNID Nov 2026').split(',')  # completed campaigns to brief
JS = r"""([CAMP,LAST2])=>{const T=window.__test,{DATA,DISTS,UC,agg,iAgg,siaAgg,SIAORD,INTRA,rdyAvg,ttGet}=T;const D=DISTS,o={CAMP,LAST2,D,SIAORD,INTRA};
const grp=[...D.map(d=>[d,x=>x.d===d]),['DIVISION',x=>true]];
const pick=(a,ks)=>{const r={};ks.forEach(k=>r[k]=a[k]);return r};
/* profile */
o.prof=grp.map(([n,f])=>({nm:n,...siaAgg(CAMP,f)}));
const prevCamp=SIAORD[SIAORD.indexOf(CAMP)-1];o.prevCamp=prevCamp;o.profPrev=grp.map(([n,f])=>({nm:n,...siaAgg(prevCamp,f)}));
o.neap=D.map(d=>DATA.neap.find(x=>x.Round===CAMP&&x.District===d));
o.tehsils=D.map(d=>new Set(DATA.prof.filter(u=>u.r===CAMP&&u.d===d).map(u=>u.t)).size);
/* coverage / recall / missed per round and district */
const K=['n','tg','cv','cov','low95','low40','rm','cm','sd','rec','is','iv','lqn','lqP','lqI','lqF','mpn','mpP','mpI','mpF','smR'];
o.cov={};[...INTRA].forEach(r=>{o.cov[r]=grp.map(([n,f])=>({nm:n,...pick(agg(UC.filter(x=>x.r===r&&f(x))),K)}))});

o.lqFail={};LAST2.forEach(r=>{o.lqFail[r]=UC.filter(x=>x.r===r&&x.lq&&x.lq!=='Pass').map(x=>({d:x.d,t:x.t,u:x.u,lq:x.lq,lm:x.lm,l1:x.l1,l2:x.l2,l3:x.l3,l4:x.l4,l5:x.l5,l6:x.l6}))});
/* LQAS missed-children reasons, still-missed and UC lists */
const sumk=(rows,k)=>rows.reduce((a,x)=>a+(x[k]||0),0);
o.lqm={};LAST2.forEach(r=>{o.lqm[r]=grp.map(([n,f])=>{const z=UC.filter(x=>x.r===r&&f(x)&&x.lq);return {nm:n,lots:z.length,lm:sumk(z,'lm'),l1:sumk(z,'l1'),l2:sumk(z,'l2'),l3:sumk(z,'l3'),l4:sumk(z,'l4'),l5:sumk(z,'l5'),l6:sumk(z,'l6')}})});
o.sm={};LAST2.forEach(r=>{o.sm[r]=grp.map(([n,f])=>{const z=UC.filter(x=>x.r===r&&f(x));return {nm:n,sm:sumk(z,'sm'),stref:sumk(z,'stref'),lo:sumk(z,'lo'),lor:sumk(z,'lor')}})});
o.icmUC={};LAST2.forEach(r=>{o.icmUC[r]=UC.filter(x=>x.r===r&&((x.pa||0)>0||(x.ma||0)>0)).map(x=>({d:x.d,t:x.t,u:x.u,pa:x.pa||0,ma:x.ma||0,tv:x.tv||0,nt:x.nt||0}))});
o.lowUC={};LAST2.forEach(r=>{o.lowUC[r]=UC.filter(x=>x.r===r&&x.cov!=null&&x.cov<.95).sort((a,b)=>a.cov-b.cov).map(x=>({d:x.d,t:x.t,u:x.u,tg:x.tg,cv:x.cv,cov:x.cov,sd:x.sd}))});
o.lowSD={};LAST2.forEach(r=>{o.lowSD[r]=UC.filter(x=>x.r===r&&x.sd!=null&&x.rm>0&&Math.round(x.sd*100)<40).length});
/* MPQA for the briefed campaigns and the upcoming one */
o.mpqR={};[...LAST2,CAMP].forEach(r=>{o.mpqR[r]=grp.map(([n])=>{const z=DATA.mpq.filter(x=>x.r===r&&(n==='DIVISION'||x.d===n));const av=k=>z.length?z.reduce((a,x)=>a+(x[k]||0),0)/z.length:null;return {nm:n,n_uc:z.length,pass:z.filter(x=>x.mp>=90).length,int:z.filter(x=>x.mp>=70&&x.mp<90).length,fail:z.filter(x=>x.mp<70).length,mp:av('mp'),ds:av('ds'),fv:av('fv')}})});
o.mpqLowR={};[...LAST2,CAMP].forEach(r=>{o.mpqLowR[r]=DATA.mpq.filter(x=>x.r===r&&x.mp!=null&&x.mp<90).map(x=>({d:x.d,t:x.t,u:x.u,mp:x.mp,ds:x.ds,fv:x.fv,s:x.s}))});o.mpqi=DATA.mpqi;
/* ICM */
o.icm={};LAST2.forEach(r=>{o.icm[r]=grp.map(([n,f])=>{const a=iAgg({round:r},{d:n==='DIVISION'?'ALL':n,t:'ALL'});return {nm:n,...pick(a,['cl','hh','seen','vac','nt','tv','away','ref','rec','fmp','ts','fm','poor','miss','dm','dmp'])}})});
/* market survey */
o.ms={};LAST2.forEach(r=>{o.ms[r]=grp.map(([n,f])=>{const z=DATA.ms.filter(x=>x.Campaign===r&&(n==='DIVISION'||x.District===n));const s=k=>z.reduce((a,x)=>a+(x[k]||0),0);return {nm:n,sites:z.length,chk:s('child_0_59_checked'),mk:s('child_0_59_marked'),miss:s('total_missed'),nov:s('team_not_visited'),tmc:s('team_missed_child'),away:s('child_away'),ref:s('refusal'),oth:s('other')}})});
/* readiness */
o.rdyKeys=DATA.rdyk;o.rdy=grp.map(([n,f])=>({nm:n,v:DATA.rdyk.map(k=>{const x=rdyAvg(CAMP,k,u=>n==='DIVISION'?D.includes(u.d):u.d===n);return x==null?null:Math.min(1,x)}),ucs:DATA.rdy.filter(u=>u.r===CAMP&&(n==='DIVISION'?D.includes(u.d):u.d===n)).length}));
/* AIC training */
o.aict=grp.map(([n])=>{const z=DATA.aict.filter(x=>x.r===CAMP&&(n==='DIVISION'||x.D===n));const s=k=>z.reduce((a,x)=>a+(x[k]||0),0);return {nm:n,sess:z.length,ucs:new Set(z.map(x=>x.D+'|'+x.u)).size,e:s('e'),a:s('a'),f:s('f'),nw:s('n'),short:z.filter(x=>x.du!=null&&x.du<180).length}});
o.aicReq=DATA.mon.filter(m=>m.Round===CAMP&&m.Source==='AIC/UCMO training'&&m.District==='DIVISION').map(m=>({i:m.Indicator,p:m.Pct,n:m.N}));
o.aicc=grp.map(([n])=>{const z=DATA.aicc.filter(x=>x.r===CAMP&&(n==='DIVISION'||x.d===n));const s=k=>z.reduce((a,x)=>a+(x[k]||0),0);return {nm:n,ucs:z.length,aic:s('n'),g:s('g'),f:s('f')}});
/* team training */
o.ttind=DATA.ttind;o.tt=['DIVISION',...D].map(d=>{const q=ttGet(CAMP,d,null);return q?{nm:d,s:q.s,uc:q.uc,exp:q.exp,pa:q.pa,fe:q.fe,nw:q.nw,du:q.du,i:q.i}:{nm:d}});
/* MPQA */
o.mpq=grp.map(([n])=>{const z=DATA.mpq.filter(x=>x.r===CAMP&&(n==='DIVISION'||x.d===n));const av=k=>z.length?z.reduce((a,x)=>a+(x[k]||0),0)/z.length:null;return {nm:n,n_uc:z.length,pass:z.filter(x=>x.mp>=90).length,int:z.filter(x=>x.mp>=70&&x.mp<90).length,fail:z.filter(x=>x.mp<70).length,mp:av('mp'),ds:av('ds'),fv:av('fv')}});
o.mpqLow=DATA.mpq.filter(x=>x.r===CAMP&&x.mp!=null&&x.mp<90).map(x=>({d:x.d,t:x.t,u:x.u,mp:x.mp}));
return o}"""
TBL = """()=>[...document.querySelectorAll('#svroot table')].map(t=>{let h=null,e=t;for(let i=0;i<6&&e;i++){const hh=e.querySelector&&e.querySelector('h3');if(hh){h=hh.innerText;break}e=e.parentElement}return {h,t:[...t.querySelectorAll('tr')].map(r=>[...r.children].map(x=>x.innerText))}})"""
def main():
    from playwright.sync_api import sync_playwright
    s = open(os.path.join(ROOT, 'index.html'), encoding='utf8').read()
    s = s.replace('window.__test={', 'window.__test={SIAORD,INTRA,LAT,DISTS,SIASH,UC,DATA,iAgg,cAgg,siaAgg,PROFALL,rsel,rdyAvg,ttGet,', 1)
    tmp = os.path.join(ROOT, '_dtf.html'); open(tmp, 'w', encoding='utf8').write(s)
    class Q(http.server.SimpleHTTPRequestHandler):
        def __init__(self, *a, **k): super().__init__(*a, directory=ROOT, **k)
        def log_message(self, *a): pass
    socketserver.TCPServer.allow_reuse_address = True
    srv = socketserver.TCPServer(('127.0.0.1', 0), Q); port = srv.server_address[1]
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    try:
        with sync_playwright() as p:
            b = p.chromium.launch(); pg = b.new_page(viewport={'width': 1400, 'height': 900})
            pg.goto(f'http://127.0.0.1:{port}/_dtf.html'); pg.wait_for_timeout(4000)
            out = pg.evaluate(JS, [CAMPAIGN, LAST2])
            out['sv'] = {}
            for h in ('sv-sc', 'sv-es'):
                pg.goto(f'http://127.0.0.1:{port}/index.html#{h}'); pg.wait_for_timeout(5000)
                out['sv'][h] = pg.evaluate(TBL)
            b.close()
    finally:
        srv.shutdown(); os.remove(tmp)
    out['surv'] = json.load(open(os.path.join(ROOT, 'surv', 'surv.json'), encoding='utf8'))['glob']
    out['confirmed'] = json.load(open(os.path.join(ROOT, 'surv', 'confirmed.json'), encoding='utf8'))
    json.dump(out, open(os.path.join(ROOT, 'tools', 'dtf', 'dtf_data.json'), 'w'))
    print('ok', len(json.dumps(out)))
main()
