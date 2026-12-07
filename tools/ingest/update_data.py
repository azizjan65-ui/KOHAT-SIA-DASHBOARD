"""Refresh the dashboard DATA (index.html) from the latest MPQA and Team Training Monitoring exports of the current campaign.
Usage: python3 tools/ingest/update_data.py <MPQA.xls> <TeamTrainingMonitoring.zip|csv> [campaign]"""
import sys, os, json, re, glob, zipfile, tempfile
sys.path.insert(0, os.path.dirname(__file__))
import tt_ingest, mpqa_ingest
ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..'))
mp_path, tt_path = sys.argv[1], sys.argv[2]; CAMP = sys.argv[3] if len(sys.argv) > 3 else 'NID Dec 2026'
if tt_path.lower().endswith('.zip'):
    tmp = tempfile.mkdtemp(); zipfile.ZipFile(tt_path).extractall(tmp); tt_path = sorted(glob.glob(tmp + '/*.csv'))[-1]
p = os.path.join(ROOT, 'index.html'); s = open(p, encoding='utf-8').read(); i = s.find('const DATA=') + 11
D, j = json.JSONDecoder().raw_decode(s[i:]); assert json.dumps(D, separators=(',', ':'), ensure_ascii=False) == s[i:i + j]
# ---- MPQA: reported UCs only (as for earlier campaigns)
allr = mpqa_ingest.rows(mp_path, CAMP); new = [x for x in allr if x['mp'] is not None]
D['mpqn'] = [x for x in D['mpqn'] if x['r'] != CAMP] + [{'r': CAMP, 'k': x['k'], 'd': x['d'], 't': x['t'], 'u': x['u']} for x in allr if x['mp'] is None]
print('MPQA planned', len(allr), 'of which not reported', sum(1 for x in allr if x['mp'] is None))
pk = {x['k'] for x in D['prof'] if x['r'] == CAMP}; miss = [x['k'] for x in new if x['k'] not in pk]
print('MPQA rows', len(new), 'previously', sum(1 for x in D['mpq'] if x['r'] == CAMP), 'not in NEAP profile:', miss)
D['mpq'] = [x for x in D['mpq'] if x['r'] != CAMP] + new
# ---- Team training
ucn = lambda t, dist: {re.sub(r'[^A-Z0-9]', '', x['u'].upper()) for x in D['prof'] if x['r'] == CAMP and x['d'] == dist}
import csv
rows = tt_ingest.rows(tt_path, CAMP)
z = [x for x in csv.DictReader(open(tt_path, encoding='utf-8-sig')) if x['district_name'] in tt_ingest.KOH]
for x in z: x['tehsil_name'] = x['tehsil_name'].upper().strip()
for r in rows:
    zz = [x for x in z if (r['D'] == 'DIVISION' or x['district_name'] == r['D']) and (r['T'] is None or x['tehsil_name'] == r['T'])]
    r['uc'] = len({(x['district_name'], re.sub(r'[^A-Z0-9]', '', x['ucs'].upper())) for x in zz if x['ucs'].strip()})
    du = [0, 0, 0]
    for x in zz:
        m = tt_ingest.I(x['duration']); du[0 if m < 180 else (1 if m <= 240 else 2)] += 1
    r['du'] = du
    for k in ('chalk', 'other', 'brief'): r['i'][k] = None
print('TT sessions', rows[0]['s'], 'previously', next(x['s'] for x in D['tt'] if x['r'] == CAMP and x['D'] == 'DIVISION' and x['T'] is None))
D['tt'] = [x for x in D['tt'] if x['r'] != CAMP] + rows
open(p, 'w', encoding='utf-8').write(s[:i] + json.dumps(D, separators=(',', ':'), ensure_ascii=False) + s[i + j:])
print('index.html updated')
