"""UC-level ICM poorly covered / missed areas for every intra-campaign round -> tools/dtf/icm_uc.json  (run from repo root)"""
import json, os, threading, http.server, socketserver
ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..'))
JS = "()=>{const {INTRA,UC}=window.__test;const o={};INTRA.forEach(r=>{o[r]=UC.filter(x=>x.r===r&&((x.pa||0)>0||(x.ma||0)>0)).map(x=>({d:x.d,t:x.t,u:x.u,pa:x.pa||0,ma:x.ma||0}))});const q={};INTRA.forEach(r=>{q[r]=UC.filter(x=>x.r===r&&x.lq).map(x=>({d:x.d,t:x.t,u:x.u,lq:x.lq,lm:x.lm||0,l1:x.l1||0,l2:x.l2||0,l3:x.l3||0,l4:x.l4||0,l5:x.l5||0,l6:x.l6||0}))});return {icm:o,lq:q}}"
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
        b = p.chromium.launch(); pg = b.new_page()
        pg.goto(f'http://127.0.0.1:{port}/_dtf.html'); pg.wait_for_timeout(4000)
        out = pg.evaluate(JS); b.close()
finally:
    srv.shutdown(); os.remove(tmp)
json.dump(out['icm'], open(os.path.join(ROOT, 'tools', 'dtf', 'icm_uc.json'), 'w'))
json.dump(out['lq'], open(os.path.join(ROOT, 'tools', 'dtf', 'lqas_uc.json'), 'w'))
print({k: len(v) for k, v in out['icm'].items()}, {k: len(v) for k, v in out['lq'].items()})
