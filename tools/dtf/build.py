from pptx.dml.color import RGBColor
"""Build the Divisional Task Force Meeting deck from dtf_data.json (see extract.py).
Usage (repo root):  python3 tools/dtf/extract.py && python3 tools/dtf/build.py
Writes tools/dtf/out/Divisional_Task_Force_Meeting.pptx and decks/ALL_dtf.pptx.txt (the file the dashboard button downloads).
"""
import json, os, sys, base64, datetime
sys.path.insert(0, os.path.dirname(__file__))
from lib import *

HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.abspath(os.path.join(HERE, '..', '..'))
d = json.load(open(os.path.join(HERE, 'dtf_data.json')))
TODAY = os.environ.get('DTF_DATE') or datetime.date.today().strftime('%-d %B %Y')
D = d['D']; N = [x.title() for x in D]; NN = N + ['Division']
CAMP = d['CAMP']; CS = CAMP.replace(' 2026', ''); L1, L2 = d['LAST2']; S1, S2 = L1.replace(' 2026', ''), L2.replace(' 2026', '')
FOOT = 'Divisional Task Force Meeting  ·  Kohat Division  ·  Polio Eradication Programme'
pc = lambda v, p=1: '–' if v is None else f'{v*100:.{p}f}%'
nf = lambda v: '–' if v is None else f'{int(round(v)):,}'
dk = Deck(FOOT)

# ------------------------------------------------------------------ 1 title
sl = dk.slide(); rect(sl, 0, 0, W, H, C['teal'])
for (cx, cy, r, col) in [(11.2, 1.3, 3.4, '0F4A47'), (12.6, 6.3, 2.6, '0F4A47'), (9.4, 5.6, 1.5, '135853')]:
    rect(sl, cx - r / 2, cy - r / 2, r, r, col, shape=MSO_SHAPE.OVAL)
rect(sl, 0.9, 2.05, 0.1, 2.55, C['gold'])
text(sl, 1.2, 1.55, 9, 0.4, 'POLIO ERADICATION PROGRAMME  ·  KOHAT DIVISION', 14, True, 'A9D8CF')
text(sl, 1.2, 2.0, 10.5, 1.8, ['Divisional Task', 'Force Meeting'], 54, True, 'white', spacing=0)
text(sl, 1.2, 4.0, 10, 0.5, 'Commissioner Office, Kohat', 22, False, 'gold')
text(sl, 1.2, 4.75, 10.5, 0.4, 'Hangu  ·  Karak  ·  Kohat  ·  Kurram  ·  Orakzai', 16, False, 'white')
text(sl, 1.2, 5.25, 10.5, 0.4, f'Briefing prepared {TODAY}  ·  {CS}, 12 to 15 December 2026', 13, False, 'A9D8CF', italic=True)
rect(sl, 0, H - 0.22, W, 0.22, C['gold'])
dk.n = 1

# ------------------------------------------------------------------ 2 agenda
sl = dk.slide(); header(dk, sl, 'Agenda', 'Seven items for the Task Force')
items = [('Global polio update', 'Wild and vaccine-derived poliovirus worldwide and in Pakistan'),
         ('Polio cases in Kohat Division', 'Case table, spot map and the most recent case in each district'),
         (f'Operational profile, {CAMP}', 'Target children, AICs and teams from the NEAP'),
         ('Last two campaigns', f'Coverage, missed children, ICM, LQAS and market survey: {S1} and {S2}'),
         ('Surveillance indicators', 'District-wise AFP surveillance performance'),
         ('Environmental surveillance', 'Sites, spot map and sample results'),
         (f'{CAMP}: pre-campaign status', 'Readiness, trainings and micro plans before 12 December')]
for i, (t, s) in enumerate(items):
    col = i // 4; row = i % 4; x = 0.6 + col * 6.2; y = 1.5 + row * 1.35
    card(sl, x, y, 5.95, 1.15)
    b = rect(sl, x + 0.18, y + 0.2, 0.75, 0.75, C['teal2'], shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.18); shape_text(b, str(i + 1), 28, True, 'white')
    text(sl, x + 1.15, y + 0.17, 4.7, 0.45, t, 19, True, 'teal'); text(sl, x + 1.15, y + 0.62, 4.7, 0.45, s, 12, False, 'muted')
# decorative tile
x, y = 6.8, 4.4 + 0.0
card(sl, x - 0.0 + 0.0, 5.6, 5.95, 1.15, 'teal', 'teal')
text(sl, 7.05, 5.68, 5.5, 1.0, [[('Where we are', {'size': 11, 'bold': True, 'color': 'gold'})], [(f'{CS} starts on 12 December. This briefing closes with the gaps to fix before then.', {'size': 14, 'color': 'white'})]], anchor='m')

# ------------------------------------------------------------------ 3 global
G = d['surv']; wpv = {r[0]: r[1:] for r in G['wpv']}
sl = dk.slide(); header(dk, sl, 'Global polio update: wild poliovirus (WPV1)', 'Cases in 2026 to date compared with 2025', 1,
                        source='Source: GPEI Polio This Week (2 Dec 2026), WHO EMRO (Afghanistan, to 1 Nov 2026), NEOC and RRL Islamabad. Figures change every week.')
for i, c in enumerate(['Pakistan', 'Afghanistan', 'Global']):
    a = wpv[c]; kpi(sl, 0.5 + i * 2.22, 1.28, 2.1, 1.5, str(a[0]), c, f'2026 WPV1 cases  ·  {a[1]} same point 2025, {a[2]} in all 2025', tone='fail' if c == 'Pakistan' else None)
card(sl, 0.5, 2.95, 6.55, 2.9); card_title(sl, 0.5, 2.95, 6.55, 'WPV1 cases by country', '2026 to date, same period 2025, and all of 2025')
bar_chart(sl, 0.6, 3.55, 6.35, 2.27, ['Pakistan', 'Afghanistan', 'Global'], [('2026 to date', [wpv[c][0] for c in ['Pakistan', 'Afghanistan', 'Global']]), ('2025 same period', [wpv[c][1] for c in ['Pakistan', 'Afghanistan', 'Global']]), ('All of 2025', [wpv[c][2] for c in ['Pakistan', 'Afghanistan', 'Global']])],
          [C['fail'], C['grey'], 'C9D3D1'], fmt='0', gap=60, overlap=-5)
cv = {}
for c, t, n in G['cv']: cv[c] = cv.get(c, 0) + n
top = sorted(cv.items(), key=lambda x: -x[1])[:6]
card(sl, 7.25, 1.28, 5.6, 4.57); card_title(sl, 7.25, 1.28, 5.6, 'Vaccine-derived poliovirus (cVDPV)', f'{G["cvt"][0]} cases worldwide in 2026 ({G["cvt"][1]} at this point in 2025, {G["cvt"][2]} in all of 2025)')
bar_chart(sl, 7.35, 1.95, 5.4, 3.85, [t[0] for t in top], [('cVDPV cases 2026', [t[1] for t in top])], [C['teal3']], kind='bar', fmt='0', legend=False, gap=45, lsize=11, vmin=0)
pk = wpv['Pakistan']; af = wpv['Afghanistan']
callout(sl, 0.5, 5.98, 12.35, 0.62, [[(f'Pakistan has {pk[0]} WPV1 cases in 2026 against {pk[1]} at the same point in 2025. Afghanistan reports {af[0]}, more than five times its {af[1]} of last year.', {'size': 13})]], 'Key message', size=13)
# fix: callout sits above source line

# ------------------------------------------------------------------ 4 pakistan
sl = dk.slide(); header(dk, sl, 'Pakistan: WPV1 cases in 2026 and detections in sewage', 'Where cases were found, and what environmental surveillance is showing', 1,
                        source='Source: GPEI Polio This Week (2 Dec 2026); WHO Polio IHR Emergency Committee (13 Nov 2026); EOC and RRL Islamabad.')
card(sl, 0.5, 1.3, 7.1, 4.4); card_title(sl, 0.5, 1.3, 7.1, 'WPV1 cases by province, 2026')
rows = []
for r in G['pk']:
    tot = r[0].startswith('Pakistan'); hot = r[1] > 0 and not tot
    rows.append([(r[0], {}), (str(r[1]), {'fill': C['fail_s'] if hot else None, 'color': 'fail' if hot else 'ink', 'bold': True}), (r[2] or '–', {'align': 'l', 'size': 10})])
table(sl, 0.7, 1.85, 6.7, ['Province', 'Cases', 'Districts'], rows, [2.4, 0.8, 3.5], row_h=0.58, align=['l', 'c', 'l'], bold_last=True)
card(sl, 7.8, 1.3, 5.05, 4.4); card_title(sl, 7.8, 1.3, 5.05, 'WPV1 in environmental samples', 'Positive sewage samples across Pakistan')
ks = G['pkes']['rows']
kpi(sl, 8.0, 1.95, 2.3, 1.45, ks[0][1], 'Positive samples, 2026', 'to 15 September', tone='fail'); kpi(sl, 10.45, 1.95, 2.25, 1.45, ks[1][1], 'Positive samples, 2025', 'full year')
text(sl, 8.0, 3.6, 4.7, 2.0, [[('Latest GPEI update (2 Dec): ', {'bold': True}), (f'{ks[2][1]} positive samples ({ks[2][2]}).', {})], [('Previous update (25 Nov): ', {'bold': True}), (f'{ks[3][1]} positive samples ({ks[3][2]}).', {})], [('Kohat Division: ', {'bold': True}), ('one WPV1 case in 2026 (Karak, S.G. Khel UC, onset 8 Nov 2026).', {})]], 12, False, 'ink', spacing=7)
callout(sl, 0.5, 5.85, 12.35, 0.72, [[('Ten of the twelve cases are in Khyber Pakhtunkhwa, including Karak in this Division and the neighbouring districts of Bannu, Khyber and North Waziristan. The Division must keep its guard up.', {'size': 13})]], 'Key message')

# ------------------------------------------------------------------ 5 cases table
cf = d['confirmed']; wp = [c for c in cf if c['cls'] == 'WPV1']; cp = [c for c in cf if c['cls'] != 'WPV1']
sl = dk.slide(); header(dk, sl, 'Polio cases in Kohat Division', 'Confirmed (WPV1) and polio-compatible cases, 2019 to 2026', 2, source='Source: EOC confirmed and compatible case list. RI = routine immunization OPV doses; SIA = doses received in campaigns.')
by = {}
for c in cf: by.setdefault(D[c['d']], []).append(c)
kpi(sl, 0.5, 1.28, 1.9, 1.15, str(len(wp)), 'WPV1 cases', '2019 to 2026', tone='fail'); kpi(sl, 2.5, 1.28, 1.9, 1.15, str(len(cp)), 'Compatible cases', '2020 and 2021', tone='watch')
y26 = [c for c in cf if c['year'] == 2026]
kpi(sl, 4.5, 1.28, 1.9, 1.15, str(len(y26)), 'Cases in 2026', 'Karak (S.G. Khel)', tone='fail')
text(sl, 6.65, 1.28, 6.2, 1.15, [[('Cases by district  ', {'bold': True, 'color': 'teal', 'size': 12})]] + [[(f'{N[D.index(k)] if k in D else k}: ', {'bold': True}), (f"{sum(1 for c in v if c['cls']=='WPV1')} WPV1" + (f", {sum(1 for c in v if c['cls']!='WPV1')} compatible" if any(c['cls'] != 'WPV1' for c in v) else ''), {})] for k, v in sorted(by.items(), key=lambda x: D.index(x[0]))] + [[('Kurram: ', {'bold': True}), ('no case', {})]], 11.5, False, 'ink', anchor='m', spacing=0)
rows = []
for c in sorted(cf, key=lambda c: (-c['year'], -c['n'])):
    w = c['cls'] == 'WPV1'; col = 'fail' if w else 'watch'; fill = C['fail_s'] if w else C['watch_s']
    rows.append([(c['cls'], {'fill': fill, 'color': col, 'bold': True}), str(c['year']), N[c['d']], c['teh'].title(), c['ucn'].title(), c['epid'], c['onset'].replace('-', '/'), f"{c['age']} m", c['sex'], str(c['ri']), str(c['sia'])])
table(sl, 0.5, 2.5, 12.35, ['Class', 'Year', 'District', 'Tehsil', 'Union council', 'EPID number', 'Onset', 'Age', 'Sex', 'RI doses', 'SIA doses'], rows, [1.1, 0.65, 0.95, 1.7, 1.9, 1.4, 1.1, 0.7, 0.55, 0.85, 1.05], row_h=0.3, head_h=0.36, size=10.5, align=['c', 'c', 'l', 'l', 'l', 'c', 'c', 'c', 'c', 'c', 'c'], first_bold=False)
callout(sl, 0.5, 6.12, 12.35, 0.55, [[('Latest: S.G. Khel UC, Takht-e-Nasrati (Karak), onset 8 Nov 2026. Before it the last cases were two in Darra Adam Khel (Kohat) in 2024.', {'size': 12})]], 'Most recent case', 'fail', size=12)

# ------------------------------------------------------------------ 6 spot map
sl = dk.slide(); header(dk, sl, 'Spot map: polio cases in Kohat Division', 'Confirmed WPV1 (red) and polio-compatible (orange) cases by year of onset', 2, source='Source: EOC case list and UC boundaries. Colour shows year of onset; each box gives the case details.')
ih = 5.55; iw = ih * 1500 / 801
sl.shapes.add_picture(os.path.join(HERE, 'maps', 'cases_map.jpg'), Inches((W - iw) / 2), Inches(1.2), Inches(iw), Inches(ih))


# ------------------------------------------------------------------ 7 most recent case: Karak
import datetime as _dt
rc = json.load(open(os.path.join(HERE, 'maps', 'recent_cases.json')))
kc = rc['1']; kall = sorted([c for c in cf if c['d'] == 1], key=lambda c: _dt.datetime.strptime(c['onset'], '%d-%m-%Y'), reverse=True)
mon = lambda s: _dt.datetime.strptime(s, '%d-%m-%Y').strftime('%-d %b %Y')
sl = dk.slide(); header(dk, sl, 'Most recent polio case: Karak district', f"Confirmed WPV1, UC {kc['ucn'].title()}, tehsil {kc['teh'].title()}, onset {mon(kc['onset'])}", 2, source='Source: EOC confirmed and compatible case list and UC boundaries. RI = routine immunization OPV doses; SIA = doses received in campaigns. Blinking red spot = the 2026 case; smaller spots = earlier cases (orange = polio-compatible).')
km = json.load(open(os.path.join(HERE, 'maps', 'karak_case.json')))
ih = 5.3; iw = ih * km['ratio']
sl.shapes.add_picture(os.path.join(HERE, 'maps', 'karak_case.png'), Inches(0.5), Inches(1.28), Inches(iw), Inches(ih))
dot = rect(sl, 0.5 + km['px'] * iw - 0.15, 1.28 + km['py'] * ih - 0.15, 0.3, 0.3, C['fail'], 'white', shape=MSO_SHAPE.OVAL, lw=2.25)
blink(sl, dot)
cx = 0.5 + iw + 0.25; cw = W - cx - 0.48
card(sl, cx, 1.28, cw, 2.75, 'white'); rect(sl, cx, 1.28, 0.09, 2.75, C['fail'])
text(sl, cx + 0.25, 1.36, cw - 2.0, 0.4, f"{kc['ucn'].title()} UC, {kc['teh'].title()}", 17, True, 'teal')
b = rect(sl, cx + cw - 1.65, 1.38, 1.5, 0.34, C['fail_s'], shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.3); shape_text(b, f"WPV1  {kc['year']}", 12, True, 'fail')
det = [('EPID number', kc['epid']), ('Date of onset', mon(kc['onset'])), ('Age and sex', f"{kc['age']} months, {'male' if kc['sex']=='M' else 'female'}"), ('RI doses (routine)', str(kc['ri'])), ('SIA doses (campaigns)', str(kc['sia'])), ('District', 'Karak')]
for k, (lab, val) in enumerate(det):
    col = k % 2; row = k // 2; x = cx + 0.25 + col * (cw - 0.4) / 2; y = 1.95 + row * 0.67
    text(sl, x, y, (cw - 0.4) / 2 - 0.1, 0.25, lab, 10.5, False, 'muted'); text(sl, x, y + 0.24, (cw - 0.4) / 2 - 0.1, 0.35, val, 14, True, 'ink')
text(sl, cx, 4.2, cw, 0.3, 'All polio cases in Karak, most recent first', 13, True, 'teal')
rows = [[(c['cls'], {'fill': C['fail_s'] if c['cls'] == 'WPV1' else C['watch_s'], 'color': 'fail' if c['cls'] == 'WPV1' else 'watch', 'bold': True}), str(c['year']), c['ucn'].title(), c['teh'].title(), mon(c['onset']), c['epid']] for c in kall]
table(sl, cx, 4.52, cw, ['Class', 'Year', 'Union council', 'Tehsil', 'Onset', 'EPID'], rows, [1.0, 0.55, 1.2, 1.35, 1.0, 1.25], row_h=0.3, head_h=0.34, size=9.5, head_size=9.5, align=['c', 'c', 'l', 'l', 'c', 'c'], first_bold=False)

# ------------------------------------------------------------------ 7 profile
pf = d['prof']; pv = d['profPrev']; tot = pf[-1]; tp = pv[-1]
sl = dk.slide(); header(dk, sl, f'Operational profile: {CAMP}', 'Target children, area in-charges and teams from the NEAP', 3, source=f'Source: NEAP, {CAMP}. Change is against {d["prevCamp"]}. Children are under 5 years.')
ks = [(nf(tot['hh']), 'Target children', 'under 5 years'), (nf(tot['n']), 'Union councils', f'{sum(d["tehsils"])} tehsils'), (nf(tot['aic']), 'Area in-charges', 'AICs'), (nf(tot['mob']), 'Mobile teams', ''), (nf(tot['fix']), 'Fixed teams', ''), (nf(tot['tr']), 'Transit teams', '')]
for i, (v, l, s) in enumerate(ks): kpi(sl, 0.5 + i * 2.08, 1.28, 1.95, 1.3, v, l, s)
rows = []
for i in range(6):
    p = pf[i]; nm = NN[i]
    rows.append([nm, str(sum(d['tehsils'])) if i == 5 else str(d['tehsils'][i]), nf(p['n']), nf(p['hh']), nf(p['aic']), nf(p['mob']), nf(p['fix']), nf(p['tr']), f"{p['hpm']:.0f}"])
table(sl, 0.5, 2.75, 7.9, ['District', 'Tehsils', 'UCs', 'Target children', 'AICs', 'Mobile teams', 'Fixed teams', 'Transit teams', 'Children per mobile team'], rows, [1.2, 0.75, 0.6, 1.1, 0.7, 0.85, 0.8, 0.85, 1.1], row_h=0.39, head_h=0.6, size=12, bold_last=True)
card(sl, 8.6, 2.75, 4.25, 3.0); card_title(sl, 8.6, 2.75, 4.25, 'Mobile teams by district')
bar_chart(sl, 8.65, 3.2, 4.15, 2.5, N, [('Mobile teams', [p['mob'] for p in pf[:5]])], [C['teal2']], kind='bar', fmt='#,##0', legend=False, lsize=11, gap=40, font=11, vmin=0)
dm = tot['mob'] - tp['mob']; dh = tot['hh'] - tp['hh']; da = tot['aic'] - tp['aic']; dt = tot['tr'] - tp['tr']
callout(sl, 0.5, 5.9, 12.35, 0.7, [[(f'{nf(tot["mob"])} mobile teams reach {nf(tot["hh"])} children, about {tot["hpm"]:.0f} children per team. Against {d["prevCamp"].replace(" 2026","")}: target {dh:+,}, AICs {da:+}, mobile teams {dm:+}, transit teams {dt:+}.', {'size': 12.5})]], 'Key message')


# ------------------------------------------------------------------ 8b profile: EPI techs, LHWs, supervisory staff
import re as _re
PD = json.loads(_re.search(r'const PROFD=(\{.*?\});\s*window\.opXls', open(os.path.join(ROOT, 'index.html')).read(), _re.S).group(1))
sl = dk.slide(); header(dk, sl, f'Operational profile: EPI technicians, LHWs and supervisory staff', f'Health workforce supporting {CAMP}, by district', 3, source='Source: Divisional operational profile (district polio offices). L&C Kurram = Lower and Central Kurram. Blank or – = not reported.')
cols = PD['cols']
num = lambda v: float(v.replace(',', '')) if v and v.strip('–').strip() and v.replace(',', '').replace('.', '').isdigit() else None
hdrs = ['Indicator'] + cols
rows = []
want = ['EPI Tech and LHWs', 'SUPERVISORY & TECHNICAL STAFF']; on = False
for r in PD['rows']:
    if 'h' in r:
        on = r['h'] in want
        if on: rows.append([(r['h'].upper(), {'fill': C['mint'], 'color': 'teal', 'bold': True, 'size': 10})] + [('', {'fill': C['mint']})] * len(cols))
        continue
    if not on: continue
    lab = r['k'].replace('EPI Teach', 'EPI Techs').strip()
    rows.append([(lab, {'bold': False})] + [(v if v else '–', {'bold': j == len(cols) - 1}) for j, v in enumerate(r['v'])])
    if r['k'].startswith('# LHWs Involved'):
        prev = PD['rows'][[x.get('k') for x in PD['rows']].index('# LHWs in District')]['v']
        rows.append([('LHWs involved in SIAs (%)', {'bold': False})] + [(f"{num(a)/num(b)*100:.0f}%" if num(a) and num(b) else '–', {**tone(num(a)/num(b), .9, .75), 'size': 10}) if num(a) and num(b) else '–' for a, b in zip(r['v'], prev)])
table(sl, 0.5, 1.28, 9.0, hdrs, rows, [2.9] + [0.85] * 7, row_h=0.285, head_h=0.4, size=10, head_size=9.5, align=['l'] + ['c'] * 7, zebra=False, first_bold=False)
get = lambda k: next(x for x in PD['rows'] if x.get('k') == k)['v']
lhw = get('# LHWs in District'); inv = get('# LHWs Involved in SIAs'); noepi = get('# UCs without EPI Center')
lowl = min(range(len(cols) - 1), key=lambda i: num(inv[i]) / num(lhw[i]))
VAC = [f"{x['k'].strip()} in {cols[i]}" for x in PD['rows'] if x.get('k') in ('DPO (District Polio Officer)', 'DSC', 'NSTOP Officer') for i in range(len(cols) - 1) if x['v'][i] in ('–', '')]
callout(sl, 9.7, 1.28, 3.15, 5.2, [[(f"{num(lhw[-1]):,.0f} LHWs work in the Division and {num(inv[-1]):,.0f} ({num(inv[-1])/num(lhw[-1])*100:.0f}%) are involved in SIAs.", {'size': 12})], [(f"Lowest LHW involvement: {cols[lowl]} ({num(inv[lowl])/num(lhw[lowl])*100:.0f}%).", {'size': 12})], [(f"{noepi[-1]} UCs have no EPI centre: " + ', '.join(f"{cols[i]} {noepi[i]}" for i in range(len(cols) - 1) if noepi[i] not in ('0', '')) + '.', {'size': 12})], [(('Posts shown as vacant: ' + '; '.join(VAC) + '.') if VAC else 'DPO, DSC and NSTOP officer posts are filled in every district.', {'size': 12})]], 'Key points', 'teal', size=12)

# ------------------------------------------------------------------ 9 coverage (districts across, campaigns under each)
c1 = d['cov'][L1]; c2 = d['cov'][L2]; CC = [c1, c2]
sm1 = d['sm'][L1]; sm2 = d['sm'][L2]; SMX = [sm1, sm2]
i1 = d['icm'][L1]; i2 = d['icm'][L2]; IC = [i1, i2]
BF = lambda t: (t, {'fill': C['mint'], 'color': 'teal', 'bold': True})
DIVF = {'fill': 'E4EEEC', 'bold': True}
def tgrid(sl, y, spec, row_h=0.34, size=10):
    groups = [('', 2)] + [(NN[i], 2) for i in range(6)]
    hdr = ['Indicator', 'Benchmark'] + [S1, S2] * 6
    rows = []
    for lab, bench, fn in spec:
        r = [(lab, {'bold': True, 'size': size, 'fill': 'FFFFFF'}), BF(bench)]
        for i in range(6):
            for k in range(2):
                v = fn(i, k)
                if not isinstance(v, tuple): v = (v, {})
                o = dict(v[1])
                if i == 5: o['bold'] = True
                r.append((v[0], o))
        rows.append(r)
    return table(sl, 0.5, y, 12.35, hdr, rows, [2.6, 1.0] + [0.73] * 12, row_h=row_h, head_h=0.34, size=size, head_size=9.5, floor=10, align=['l', 'c'] + ['c'] * 12, zebra=False, groups=groups, block_box=[(2 + 2 * i, 3 + 2 * i) for i in range(6)], group_fills=[C['teal']] * 7)

sl = dk.slide(); header(dk, sl, f'Last two campaigns: coverage, {S1} and {S2}', 'Children covered as a share of the target; each district shows both campaigns', 4, source='Source: control room data entered by UC. Same-day coverage = recorded missed children covered on the day. UCs below 40% are counted among UCs with missed children recorded.')
tgrid(sl, 1.28, [
    ('UCs', '', lambda i, k: nf(CC[k][i]['n'])),
    ('Target children', '', lambda i, k: nf(CC[k][i]['tg'])),
    ('Children covered', '', lambda i, k: nf(CC[k][i]['cv'])),
    ('Coverage', '95% or more', lambda i, k: (pc(CC[k][i]['cov']), tone(CC[k][i]['cov'], .95, .9))),
    ('Same-day coverage of missed children', '40% or more', lambda i, k: ((pc(CC[k][i]['cm'] / CC[k][i]['rm']), tone(CC[k][i]['cm'] / CC[k][i]['rm'], .4, .3)) if CC[k][i]['rm'] else ('-', {}))),
    ('UCs below 95% coverage', '0', lambda i, k: (str(CC[k][i]['low95']), tone(CC[k][i]['low95'], 0, hi=False))),
    ('UCs below 40% same-day', '0', lambda i, k: (str(CC[k][i]['low40']), tone(CC[k][i]['low40'], 0, hi=False)))])
card(sl, 0.5, 4.5, 7.3, 2.2); card_title(sl, 0.5, 4.5, 7.3, 'Coverage by district (benchmark 95%)')
bar_chart(sl, 0.55, 4.95, 7.2, 1.75, NN, [(S1, [x['cov'] for x in c1]), (S2, [x['cov'] for x in c2])], [C['grey'], C['teal2']], fmt='0.0%', vmin=0.9, vmax=1.0, major=0.05, lsize=8.5, gap=40, overlap=-5, font=9)
a1, a2 = c1[-1], c2[-1]
worst = max(range(5), key=lambda i: c2[i]['low95'])
callout(sl, 8.0, 4.5, 4.85, 2.2, [[(f'Division coverage moved from {pc(a1["cov"])} to {pc(a2["cov"])}. UCs below 95% went from {a1["low95"]} to {a2["low95"]} ({N[worst]} has {c2[worst]["low95"]}); UCs below 40% same-day coverage went from {a1["low40"]} to {a2["low40"]}. The UCs below 95% are in the backup slides.', {'size': 12})]], 'Key message', 'teal' if a2['cov'] >= .95 else 'fail')

# ------------------------------------------------------------------ 10 missed children
def mcf(i, k): a = CC[k][i]; return a['cm'] / a['rm'] if a['rm'] else None
def stt(i, k): a = CC[k][i]; return SMX[k][i]['sm'] / a['tg'] if a['tg'] else None
def str_(i, k): a = CC[k][i]; return SMX[k][i]['sm'] / a['rm'] if a['rm'] else None
sl = dk.slide(); header(dk, sl, f'Last two campaigns: missed children, {S1} and {S2}', 'Missed children recorded, covered later, and still missed; each district shows both campaigns', 4, source='Covered missed = recorded missed children covered on the same day or on the catch-up day. Still missed = recorded missed not covered. Leftover = leftover children recorded / not yet covered. Source: control room data.')
tgrid(sl, 1.28, [
    ('Missed children recorded', '', lambda i, k: nf(CC[k][i]['rm'])),
    ('Covered missed children', '', lambda i, k: nf(CC[k][i]['cm'])),
    ('Covered missed %', '95% or more', lambda i, k: (pc(mcf(i, k)), tone(mcf(i, k), .95, .9)) if mcf(i, k) is not None else '–'),
    ('Still missed against target', '0.75% or less', lambda i, k: (pc(stt(i, k), 2), tone(stt(i, k), .0075, .01, hi=False)) if stt(i, k) is not None else '–'),
    ('Still missed against recorded', '5% or less', lambda i, k: (pc(str_(i, k)), tone(str_(i, k), .05, .1, hi=False)) if str_(i, k) is not None else '–'),
    ('Recorded leftover', '', lambda i, k: nf(SMX[k][i]['lor'])),
    ('Still leftover', '', lambda i, k: nf(SMX[k][i]['lo']))], row_h=0.335)
card(sl, 0.5, 4.5, 7.3, 2.2); card_title(sl, 0.5, 4.5, 7.3, 'Missed children covered the same day (benchmark 40%)')
bar_chart(sl, 0.55, 4.93, 7.2, 1.75, NN, [(S1, [x['sd'] for x in c1]), (S2, [x['sd'] for x in c2])], [C['grey'], C['teal2']], fmt='0%', vmin=0, vmax=0.8, major=0.2, lsize=8.5, gap=40, overlap=-5, font=9)
b1, b2 = sm1[5]['sm'], sm2[5]['sm']
mc1 = a1['cm'] / a1['rm']; mc2 = a2['cm'] / a2['rm']
callout(sl, 8.0, 4.5, 4.85, 2.2, [[(f'In {S2}, {nf(a2["rm"])} children were recorded missed and {pc(mc2)} were covered (benchmark 95%; {pc(mc1)} in {S1}). Still missed: {nf(b2)} children, {pc(b2/a2["tg"],2)} of the target (benchmark 0.75% or less) and {pc(b2/a2["rm"])} of recorded missed (benchmark 5% or less). {S1}: {nf(b1)}. Leftover: {nf(sm2[5]["lor"])} recorded in {S2} ({nf(sm1[5]["lor"])} in {S1}); still leftover {nf(sm2[5]["lo"])} ({nf(sm1[5]["lo"])} in {S1}).', {'size': 11})]], 'Key message')

# ------------------------------------------------------------------ 10b what happened to missed children by district
sl = dk.slide(); header(dk, sl, 'What happened to missed children by district', f'Last two campaigns: {S1} and {S2}', 4, source='Share of recorded missed children covered the same day, covered later in the campaign, or still missed. Source: control room data.')
SEG = [('Covered same day', C['pass_']), ('Covered later', '5FA8A0'), ('Still missed', C['fail'])]
for j, (lt, lc) in enumerate(SEG):
    rect(sl, 0.5 + j * 3.0, 1.27, 0.3, 0.3, lc); text(sl, 0.9 + j * 3.0, 1.22, 2.4, 0.4, lt, 13, False, 'ink', anchor='m')
PX = [2.4, 7.7]; PW = 5.15
for k, S_ in enumerate((S1, S2)):
    r_ = rect(sl, PX[k], 1.75, PW, 0.42, C['teal']); shape_text(r_, S_, 13, True, 'white')
for i, nm_ in enumerate(NN):
    y = 2.3 + i * 0.72
    text(sl, 0.5, y, 1.8, 0.62, nm_, 14, True, 'ink', align='r', anchor='m')
    for k in (0, 1):
        a = CC[k][i]
        if not a['rm']: continue
        same = a['sd']; cov_ = a['cm'] / a['rm']; later = max(cov_ - same, 0); still = max(1 - same - later, 0)
        x = PX[k]
        for v, (lt, lc) in zip((same, later, still), SEG):
            w = PW * v
            if w <= 0: continue
            b = rect(sl, x, y, w, 0.62, lc)
            if w > 0.3: shape_text(b, f'{round(v * 100)}%', 13, True, 'white')
            x += w

# ------------------------------------------------------------------ 11 ICM
sl = dk.slide(); header(dk, sl, f'Last two campaigns: ICM, {S1} and {S2}', 'Independent campaign monitoring; each district shows both campaigns', 4, source='Recall = children vaccinated (by recall) ÷ children seen. FM seen = finger-marked ÷ children checked. NT = No Team (team did not visit); TVBMC = Team Visited but Missed the Child. Areas by UC: see backup slides.')
tgrid(sl, 1.28, [
    ('Clusters', '', lambda i, k: nf(IC[k][i]['cl'])),
    ('Children seen', '', lambda i, k: nf(IC[k][i]['seen'])),
    ('Recall', '90% or more', lambda i, k: (pc(IC[k][i]['rec']), tone(IC[k][i]['rec'], .9, .85))),
    ('FM seen', '95% or more', lambda i, k: (pc(IC[k][i]['fmp']), tone(IC[k][i]['fmp'], .95, .9))),
    ('NT (team did not visit)', '0', lambda i, k: nf(IC[k][i]['nt'])),
    ('TVBMC (visited, missed child)', '0', lambda i, k: nf(IC[k][i]['tv'])),
    ('Poorly covered areas', '0', lambda i, k: (nf(IC[k][i]['poor']), tone(IC[k][i]['poor'], 0, hi=False))),
    ('Missed areas', '0', lambda i, k: (nf(IC[k][i]['miss']), tone(IC[k][i]['miss'], 0, hi=False)))], row_h=0.33)
j1, j2 = i1[5], i2[5]
for k_, (ttl, key, bm, x0) in enumerate((('ICM recall', 'rec', 'Benchmark 90%', 0.5), ('Finger mark seen', 'fmp', 'Benchmark 95%', 4.65))):
    card(sl, x0, 4.75, 4.0, 1.95); card_title(sl, x0, 4.75, 4.0, f'{ttl} ({bm.lower()})')
    bmv = .9 if key == 'rec' else .95
    ch_ = bar_chart(sl, x0 + 0.05, 5.12, 3.9, 1.55, NN, [(S1, [x[key] for x in i1]), (S2, [x[key] for x in i2])], [C['grey'], C['teal2']], labels=True, fmt='0%', vmin=0.7, vmax=1.05, major=0.1, lsize=9, gap=25, overlap=-5, font=9)
    for si, (rowsx, red) in enumerate(((i1, 'E9A9A1'), (i2, C['fail']))):
        for pi, x in enumerate(rowsx):
            if x[key] is not None and x[key] < bmv:
                pt = ch_.plots[0].series[si].points[pi]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = RGBColor.from_string(red)
lowr = [NN[i] for i in range(5) if i2[i]['rec'] is not None and i2[i]['rec'] < .9]
callout(sl, 8.8, 4.75, 4.05, 1.95, [[(f'Division recall {pc(j1["rec"])} in {S1} and {pc(j2["rec"])} in {S2}; FM seen {pc(j2["fmp"])}.' + (f' Recall below 90%: {", ".join(lowr)}.' if lowr else ' Recall is above 90% everywhere.') + f' {S2}: {nf(j2["nt"])} children not visited (NT), {nf(j2["tv"])} missed by a visiting team (TVBMC).', {'size': 12})]], 'Key message')

# ------------------------------------------------------------------ 12 LQAS
m1 = d['ms'][L1]; m2 = d['ms'][L2]
la, lb = c1[5], c2[5]
sl = dk.slide(); header(dk, sl, 'Post campaign activities: LQAS', f'Lot quality assurance sampling, {S1} and {S2}', 4, source='LQAS: one lot per sampled UC (pass, intermediate, fail). Benchmark: every lot passes. The LQAS files have no Orakzai lots in SNID Sep. Reasons are the missed children found unvaccinated in the lot (shaded = main reason).')
for k, (S, c, x0) in enumerate(((S1, c1, 0.5), (S2, c2, 6.75))):
    card(sl, x0, 1.28, 6.1, 2.4); card_title(sl, x0, 1.28, 6.1, f'LQAS result by district, {S}', f'{c[5]["lqn"]} lots sampled: {c[5]["lqP"]} passed, {c[5]["lqI"]} intermediate, {c[5]["lqF"]} failed')
    bar_chart(sl, x0 + 0.1, 1.9, 5.9, 1.75, N, [('Pass', [x['lqP'] for x in c[:5]]), ('Intermediate', [x['lqI'] for x in c[:5]]), ('Fail', [x['lqF'] for x in c[:5]])], [C['pass_'], C['watch'], C['fail']], stacked=True, fmt='0;;', lsize=10, gap=40, font=9.5)
RS = [('Child away', 'l1'), ('Refused', 'l2'), ('Team missed child', 'l3'), ('Team did not visit', 'l4'), ('Newborn', 'l5'), ('Newly arrived or migrant', 'l6')]
fl = [(S, x) for S, r in ((S1, L1), (S2, L2)) for x in d['lqFail'][r]]
rows = [[BF('Benchmark'), BF('All lots pass'), BF(''), BF(''), BF('0')] + [BF('0')] * 6 + [BF('')]]
for S, x in fl:
    vals = [x.get(k) or 0 for _, k in RS]; mx = max(vals) if vals else 0
    main = ' / '.join(nm for (nm, _), v in zip(RS, vals) if v == mx and mx > 0) or '–'
    rows.append([S, x['u'].title(), N[D.index(x['d'])], (x['lq'], {'fill': C['fail_s'] if x['lq'] == 'Fail' else C['watch_s'], 'color': 'fail' if x['lq'] == 'Fail' else 'watch', 'bold': True}), (nf(x['lm']), {'bold': True})] + [(str(v) if v else '–', {'fill': C['watch_s'], 'bold': True} if v == mx and mx > 0 else {}) for v in vals] + [(main, {'size': 9})])
table(sl, 0.5, 3.85, 12.35, ['Campaign', 'UC not passed', 'District', 'Result', 'Missed children', 'Child away', 'Refused', 'Team missed child', 'Team did not visit', 'Newborn', 'Newly arrived', 'Main reason'], rows, [0.9, 1.3, 0.8, 1.0, 0.8, 0.7, 0.7, 0.85, 0.85, 0.7, 0.8, 1.7], row_h=0.34, head_h=0.5, size=10, head_size=9, align=['l', 'l', 'l', 'c', 'c', 'c', 'c', 'c', 'c', 'c', 'c', 'l'], zebra=False)

# ------------------------------------------------------------------ 13 market survey
sl = dk.slide(); header(dk, sl, 'Post campaign activities: market survey', f'Children checked for a finger mark at markets, health facilities and other sites, {S1} and {S2}', 4, source='Market survey has no programme benchmark; the working benchmark used here is 95% or more of children checked with a finger mark (watch 90 to 95%, below 90% fails). Source: market survey data.')
mf = lambda a: a['miss'] / a['chk'] if a['chk'] else None
rows = [[BF('Working benchmark'), BF(''), BF(''), BF('95% or more'), BF(''), BF(''), BF('95% or more')]]
for i in range(6):
    a, b = m1[i], m2[i]
    cells = [NN[i], nf(a['chk']), nf(a['miss']), (pc(1 - mf(a)), tone(1 - mf(a), .95, .9)) if mf(a) is not None else '–', nf(b['chk']), nf(b['miss']), (pc(1 - mf(b)), tone(1 - mf(b), .95, .9)) if mf(b) is not None else '–']
    if i == 5: cells = [(x[0], {**x[1], 'fill': x[1].get('fill') or 'E4EEEC', 'bold': True}) if isinstance(x, tuple) else (x, DIVF) for x in cells]
    rows.append(cells)
table(sl, 0.5, 1.28, 7.3, ['District', f'{S1}\nChecked', f'{S1}\nNo mark', f'{S1}\nFM marked %', f'{S2}\nChecked', f'{S2}\nNo mark', f'{S2}\nFM marked %'], rows, [1.5, 0.95, 0.95, 0.95, 0.95, 0.95, 0.95], row_h=0.32, head_h=0.55, size=10.5, head_size=9.5, zebra=False)
card(sl, 8.0, 1.28, 4.85, 3.2); card_title(sl, 8.0, 1.28, 4.85, 'Children with a finger mark', 'Marked ÷ checked')
bar_chart(sl, 8.05, 1.95, 4.75, 2.5, NN, [(S1, [1 - mf(x) if mf(x) is not None else 0 for x in m1]), (S2, [1 - mf(x) if mf(x) is not None else 0 for x in m2])], [C['grey'], C['teal2']], fmt='0%', vmin=0.8, vmax=1.0, major=0.05, lsize=8.5, gap=40, overlap=-5, font=9)
MR = [('Team did not visit', 'nov'), ('Team missed child', 'tmc'), ('Child away', 'away'), ('Refused', 'ref'), ('Other', 'oth')]
t1, t2 = m1[5], m2[5]
rows = [[nm] + [f'{m1[i][k]} → {m2[i][k]}' for i in range(6)] for nm, k in MR] + [['Total without a finger mark'] + [f'{m1[i]["miss"]} → {m2[i]["miss"]}' for i in range(6)]]
table(sl, 0.5, 4.4, 7.3, [f'Children not marked\n{S1} → {S2}'] + NN, rows, [2.2] + [0.85] * 6, row_h=0.275, head_h=0.44, size=10.5, head_size=9.5, bold_last=True, align=['l'] + ['c'] * 6)
top = max(MR, key=lambda x: t2[x[1]])
callout(sl, 8.0, 4.65, 4.85, 1.85, [[(f'{S2}: {pc(1-mf(t2))} of {nf(t2["chk"])} children checked had a finger mark; {nf(t2["miss"])} did not ({pc(mf(t2))}, against {pc(mf(t1))} in {S1}). The most common reason was "{top[0].lower()}" ({nf(t2[top[1]])} children).', {'size': 12})]], 'Key message')

# ------------------------------------------------------------------ 12 surveillance
tb = d['sv']['sv-sc'][0]['t']; trend = d['sv']['sv-sc'][1]['t']
sl = dk.slide(); header(dk, sl, 'AFP surveillance: main indicators by district, 2026', 'Year to date, rates annualised to a full year', 5, source=f'Source: EDCS line list, {d["surv"].get("asof","")[:0]}{G["asof"][:0]}data as of 11 Dec 2026. Rates per 100,000 children under 15. Green meets the benchmark, red does not.')
bm = [None, None, 3, 1.6, 1, 80, 80, 90, 10, 3]
def pnum(s): return float(s.replace('%', '').replace(',', ''))
hdr = ['District', 'AFP cases', 'NPAFP cases', 'NPAFP rate', 'True AFP rate', 'GBS rate', 'Stool adequacy', 'Notified ≤7 days', 'Investigated ≤48 h', 'NPEV %', 'Sabin-like %', 'Specimens']
rows = []
for r in tb[1:]:
    row = [r[0].replace('Division', 'Kohat Division')]
    for k, v in enumerate(r[1:], 1):
        if k in (1, 2, 11): row.append(v)
        else:
            val = pnum(v); b = bm[k - 1]
            row.append((v, tone(val, b)))
    rows.append(row)
bench = [('Benchmark', {'bold': True, 'color': 'teal', 'fill': C['mint']}), ('', {'fill': C['mint']}), ('', {'fill': C['mint']})] + [(t, {'fill': C['mint'], 'color': 'teal', 'bold': True}) for t in ['3 or more', '1.6 or more', '1 or more', '80% or more', '80% or more', '90% or more', '10% or more', '3% or more']] + [('', {'fill': C['mint']})]
KEEP = [0, 1, 3, 4, 5, 6, 7, 8, 9, 10]  # drop NPAFP cases and Specimens columns
pk = lambda r: [r[i] for i in KEEP]
table(sl, 0.5, 1.28, 12.35, pk(hdr), [pk(bench)] + [pk(r) for r in rows], [1.9, 1.1, 1.15, 1.2, 1.0, 1.2, 1.3, 1.4, 1.0, 1.1], row_h=0.375, head_h=0.55, size=12, head_size=10.5, bold_last=True)
card(sl, 0.5, 4.7, 6.3, 1.9); card_title(sl, 0.5, 4.7, 6.3, 'Kohat Division, trend by year')
trows = [[r[i] for i in (0, 1, 2, 5, 6, 7)] for r in trend[1:]]
table(sl, 0.65, 5.15, 6.0, ['Year', 'AFP cases', 'NPAFP rate', 'Stool adequacy', 'Notified ≤7 d', 'Investigated ≤48 h'], trows, [1.5, 0.9, 0.9, 1.1, 1.1, 1.3], row_h=0.3, head_h=0.34, size=10.5, head_size=9.5)
low = []
for r in tb[1:-1]:
    nm = r[0]
    if pnum(r[7]) < 80: low.append(f'{nm} notification within 7 days {r[7]}')
    if pnum(r[6]) < 80: low.append(f'{nm} stool adequacy {r[6]}')
    if pnum(r[8]) < 90: low.append(f'{nm} investigation within 48 hours {r[8]}')
slv = [r[0] for r in tb[1:-1] if pnum(r[10]) < 3]
dv = tb[-1]
callout(sl, 7.0, 4.7, 5.85, 1.9, [[(f'Division NPAFP rate {dv[3]} and stool adequacy {dv[6]} meet the benchmarks. ' + ('Below benchmark: ' + '; '.join(low) + '. ' if low else '') + f'Sabin-like isolation is {dv[10]} against 3%; below 3% in {", ".join(slv) if slv else "no district"}.', {'size': 12})]], 'Key message', 'teal')

# ------------------------------------------------------------------ 13 ES map
es = d['sv']['sv-es'][1]['t'][1:]
sl = dk.slide(); header(dk, sl, 'Environmental surveillance: sites and catchments', 'Four sewage collection sites and their catchment union councils', 6, source=f'Source: National ES results file (file of 16 Dec 2026, last result 16 Nov); site list reviewed June 2026. Red catchment UCs are the drainage areas of each site.')
ih = 4.55; iw = ih * 1392 / 738
sl.shapes.add_picture(os.path.join(HERE, 'maps', 'es_map.jpg'), Inches(0.5), Inches(1.28), Inches(iw), Inches(ih))
x0 = 0.5 + iw + 0.2
y26 = [r for r in es if r[2].startswith('2026')]; wp26 = sum(int(r[8]) for r in y26); n26 = sum(int(r[3]) for r in y26)
kpi(sl, x0, 1.28, W - x0 - 0.48, 1.05, '4', 'ES sites', 'Hangu, Karak, Kohat, Kurram')
kpi(sl, x0, 2.43, W - x0 - 0.48, 1.05, str(n26), 'Samples in 2026', 'data to November')
kpi(sl, x0, 3.58, W - x0 - 0.48, 1.25, str(wp26), 'WPV1-positive in 2026', (lambda mm: ('Faqirabad (Kohat), ' + mm) if wp26 else 'none')(', '.join(m for m, v in zip(['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'], [r for r in d['sv']['sv-es'][2]['t'] if r[0] == 'Faqirabad - 2026'][0][1:]) if 'WPV1' in v)), tone='fail' if wp26 else 'pass')
wpa = {}
for r in es: wpa[r[0]] = wpa.get(r[0], 0) + int(r[8])
fq = [(r[2], r[8]) for r in es if r[0] == 'Faqirabad']
callout(sl, 0.5, 5.95, 12.35, 0.62, [[(f'WPV1 has been found at Faqirabad (Kohat) in each of the last three years: ' + ', '.join(f'{y.replace("*","")}: {n}' for y, n in sorted(fq)) + '. Hangu and Karak sites had one positive sample each in 2024. No cVDPV detected at any site.', {'size': 12.5})]], 'Key message', 'fail')

# ------------------------------------------------------------------ 16 ES monthly grid (district-wise)
mt = d['sv']['sv-es'][2]['t']
site_dist = {r[0]: r[1] for r in es}
DORD = ['Hangu', 'Karak', 'Kohat', 'Kurram']
sl = dk.slide(); header(dk, sl, 'Environmental surveillance: monthly results, 2024 to 2026', 'Result of each monthly sample, by district and year', 6, source='Source: National ES results file. WPV1 and cVDPV in red; Sabin-like (SL) and NPEV in green and teal; NVI = no virus isolated; n/c = not collected; blank = month not yet reported.')
def cellfor(v):
    if not v: return ('', {'fill': 'FFFFFF'})
    if 'WPV1' in v or 'VDPV' in v: return (v, {'fill': C['fail'], 'color': 'white', 'bold': True, 'size': 9})
    if v.startswith('Not'): return ('n/c', {'fill': 'E7ECEB', 'color': 'muted', 'size': 9})
    if v == 'NVI': return ('NVI', {'fill': 'E7ECEB', 'color': 'muted', 'size': 9})
    if 'SL' in v and 'NPEV' in v: return (v, {'fill': '9AD6B8', 'color': 'ink', 'size': 9})
    if 'NPEV' in v: return (v, {'fill': 'BFE5DC', 'color': 'ink', 'size': 9})
    return (v, {'fill': C['pass_s'], 'color': 'ink', 'size': 9})
byk = {}
for r in mt[1:]:
    site, yr = r[0].rsplit(' - ', 1); byk[(yr, site_dist[site])] = r[1:]
rows = []; YC = {'2024': C['grey'], '2025': C['teal3'], '2026': C['teal']}; spac = []
for yi, yr in enumerate(['2024', '2025', '2026']):
    for k, dn in enumerate(DORD):
        v = byk.get((yr, dn), [''] * 12)
        rows.append([(yr if k == 0 else '', {'bold': True, 'fill': YC[yr], 'color': 'white', 'align': 'c', 'size': 18}), (dn, {'bold': True})] + [cellfor(x) for x in v])
    if yi < 2:
        spac.append(len(rows) + 1); rows.append([(' ', {'fill': C['bg'], 'size': 1})] * 14)
gs = table(sl, 0.5, 1.25, 12.35, ['Year', 'District'] + ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], rows, [0.7, 1.0] + [0.87] * 12, row_h=0.36, head_h=0.34, size=9, head_size=10.5, zebra=False, floor=9)
tb = gs.table
for r in spac: tb.rows[r].height = Inches(0.1)
for st in (1, 6, 11): tb.cell(st, 0).merge(tb.cell(st + 3, 0))
sites = {}
for r in es: sites[r[1]] = r[0]
text(sl, 0.5, 6.32, 12.35, 0.4, 'ES sites:  ' + '   ·   '.join(f'{k}: {sites[k]}' for k in DORD if k in sites), 10.5, False, 'muted')

# ------------------------------------------------------------------ 16 readiness
rd = d['rdy']; K = d['rdyKeys']
RIND = [('dpec', 'DPEC held in time', 'Coordination', 1), ('dc', 'DC attended', 'Coordination', 1), ('dho', 'DHO attended', 'Coordination', 1), ('must', 'Must members attended', 'Coordination', 1), ('ucmo', 'UCMO present', 'UC level', 1), ('ucsec', 'UC secretary present', 'UC level', 1), ('aic', 'AICs trained', 'Preparedness', 1), ('team', 'Teams trained', 'Preparedness', 1), ('fv', 'Micro plan field validated', 'Preparedness', 1), ('adult', 'Team members all above 18 years', 'Team composition', 1), ('local', 'Teams with local members', 'Team composition', .8), ('govt', 'Teams with a government accountable member', 'Team composition', .8), ('female', 'Teams with female members', 'Team composition', .8)]
sl = dk.slide(); header(dk, sl, f'{CAMP} pre-campaign status: NEAP readiness', 'Share of UCs meeting each readiness requirement, by district', 7, source=f'Source: NEAP readiness, {CAMP}. Each figure is the average over UCs. Green meets the benchmark (100%; 80% for local, government accountable and female teams), red does not.')
rows = []; prev = None
for k, lab, grp, b in RIND:
    i = K.index(k); r = [(lab, {'bold': False, 'size': 10.5})]
    for j in range(6):
        v = rd[j]['v'][i]; r.append((pc(v, 0) if v is not None else '–', tone(v, b - 1e-9) if v is not None else {}))
    r.insert(1, (f'{b*100:.0f}%', {'fill': C['mint'], 'color': 'teal', 'bold': True}))
    rows.append([(grp, {'color': 'teal', 'bold': True, 'size': 9.5, 'fill': C['mint']})] + r)
table(sl, 0.5, 1.28, 8.6, ['Group', 'Requirement', 'Benchmark'] + NN, rows, [1.2, 2.75, 1.05] + [0.75] * 6, row_h=0.375, head_h=0.4, size=10.5, head_size=10, zebra=False, align=['l', 'l'] + ['c'] * 7, first_bold=True)
v = lambda k: rd[5]['v'][K.index(k)]
tt_low = sorted(range(5), key=lambda i: rd[i]['v'][K.index('team')])[:3]
g_ok = [N[i] for i in range(5) if rd[i]['v'][K.index('govt')] >= .8]; f_low = [N[i] for i in range(5) if rd[i]['v'][K.index('female')] < .8]
rows_side = [
    f"Teams trained: {pc(v('team'),0)} division-wide (lowest: " + ', '.join(f"{N[i]} {pc(rd[i]['v'][K.index('team')],0)}" for i in tt_low) + ').',
    f"Teams with a government accountable member: {pc(v('govt'),0)} against an 80% benchmark; " + (('met only by ' + ', '.join(g_ok) + '.') if g_ok else 'met by no district.'),
    f"Teams with a female member: {pc(v('female'),0)}; below 80% in {', '.join(f_low) if f_low else 'no district'}.",
    f"AICs trained {pc(v('aic'),0)} and micro plans field validated {pc(v('fv'),1)}."]
callout(sl, 9.3, 1.28, 3.55, 5.0, [[(t, {'size': 12})] for t in rows_side], 'What needs attention', 'fail', size=12)


# ------------------------------------------------------------------ 18 AIC/UCMO training and composition
aic = d['aict']; ta = aic[-1]; ttd = {x['nm']: x for x in d['tt']}; tdv = ttd['DIVISION']; ac = d['aicc']
tt_l = [ttd[k] for k in D] + [tdv]; rdv = d['rdy']; Kx = d['rdyKeys']
def divrow(cells, i): return [(x[0], {**x[1], 'fill': x[1].get('fill') or 'E4EEEC', 'bold': True}) if isinstance(x, tuple) else (x, DIVF) for x in cells] if i == 5 else cells
sl = dk.slide(); header(dk, sl, f'{CAMP} pre-campaign status: AIC and UCMO trainings', 'Monitored training sessions, attendance and composition of area in-charges', 7, source=f'Source: AIC/UCMO training monitoring and NEAP, {CAMP}. Attendance benchmark 90%; government accountable and female AICs benchmark 80%. Figures cover sessions monitored so far.')
gA = lambda i: ac[i]['g'] / ac[i]['aic'] if ac[i]['aic'] else None
fA = lambda i: ac[i]['f'] / ac[i]['aic'] if ac[i]['aic'] else None
ks = [(nf(ta['sess']), 'Sessions monitored', f"{nf(ta['ucs'])} UCs covered", None), (pc(ta['a'] / ta['e'], 0), 'Attendance', f"{nf(ta['a'])} of {nf(ta['e'])} expected", 'pass' if ta['a'] / ta['e'] >= .9 else 'fail'), (pc(ta['f'] / ta['a'], 0), 'Female participants', 'of those attending', None), (pc(gA(5), 0), 'Government accountable AICs', 'benchmark 80%', 'pass' if gA(5) >= .8 else 'fail'), (pc(fA(5), 0), 'Female AICs', 'benchmark 80%', 'pass' if fA(5) >= .8 else 'fail')]
for i, (v, l, sb, tn) in enumerate(ks): kpi(sl, 0.5 + i * 2.5, 1.28, 2.35, 1.2, v, l, sb, tone=tn)
rows = [[BF('Benchmark'), BF(''), BF(''), BF(''), BF(''), BF('90% or more'), BF(''), BF('80% or more'), BF('80% or more')]]
for i in range(6):
    A = aic[i]; ra = A['a'] / A['e'] if A['e'] else None
    rows.append(divrow([NN[i], nf(A['ucs']), nf(A['sess']), nf(A['e']), nf(A['a']), (pc(ra, 0), tone(ra, .9, .8)) if ra is not None else '–', pc(A['f'] / A['a'], 0) if A['a'] else '–', (pc(gA(i), 0), tone(gA(i), .8, .6)), (pc(fA(i), 0), tone(fA(i), .8, .6))], i))
table(sl, 0.5, 2.65, 8.5, ['District', 'UCs covered', 'Sessions', 'Expected', 'Attended', 'Attendance', 'Female participants', 'Govt accountable AICs', 'Female AICs'], rows, [1.2, 0.8, 0.8, 0.85, 0.85, 0.95, 0.95, 1.1, 0.9], row_h=0.34, head_h=0.55, size=10.5, head_size=9, zebra=False)
card(sl, 9.2, 2.65, 3.65, 2.95); card_title(sl, 9.2, 2.65, 3.65, 'AIC and UCMO training attendance', 'Benchmark 90%')
bar_chart(sl, 9.25, 3.3, 3.55, 2.25, NN, [('Attendance', [x['a'] / x['e'] if x['e'] else 0 for x in aic])], [C['teal2']], fmt='0%', vmin=0.5, vmax=1.0, major=0.25, legend=False, lsize=8.5, gap=40, font=9)
lowtr = [NN[i] for i in range(5) if aic[i]['e'] and aic[i]['a'] / aic[i]['e'] < .9]
callout(sl, 0.5, 5.8, 12.35, 0.8, [[(f'AIC/UCMO training attendance is {pc(ta["a"]/ta["e"],0)}' + (f' (below 90% in {", ".join(lowtr)})' if lowtr else ' (90% or more in every district)') + f'. Government accountable AICs are {pc(gA(5),0)} and female AICs {pc(fA(5),0)} of {nf(ac[5]["aic"])} AICs (benchmark 80%).', {'size': 12})]], 'Key message')

# ------------------------------------------------------------------ 18b team trainings
sl = dk.slide(); header(dk, sl, f'{CAMP} pre-campaign status: team trainings', 'Monitored team training sessions, attendance and composition of mobile teams', 7, source=f'Source: team training monitoring and NEAP readiness, {CAMP}. Attendance benchmark 90%; government accountable and female teams benchmark 80%. Orakzai team training has not been monitored yet.')
gT = lambda i: rdv[i]['v'][Kx.index('govt')]; fT = lambda i: rdv[i]['v'][Kx.index('female')]; tr_ = lambda i: rdv[i]['v'][Kx.index('team')]
ks = [(nf(tdv['s']), 'Sessions monitored', f"{nf(tdv['uc'])} UCs covered", None), (pc(tdv['pa'] / tdv['exp'], 0), 'Attendance', f"{nf(tdv['pa'])} of {nf(tdv['exp'])} expected", 'pass' if tdv['pa'] / tdv['exp'] >= .9 else 'fail'), (pc(tdv['fe'] / tdv['pa'], 0), 'Female participants', 'of those attending', None), (pc(gT(5), 0), 'Teams with govt member', 'benchmark 80%', 'pass' if gT(5) >= .8 else 'fail'), (pc(fT(5), 0), 'Teams with a female member', 'benchmark 80%', 'pass' if fT(5) >= .8 else 'fail')]
for i, (v, l, sb, tn) in enumerate(ks): kpi(sl, 0.5 + i * 2.5, 1.28, 2.35, 1.2, v, l, sb, tone=tn)
rows = [[BF('Benchmark'), BF(''), BF(''), BF(''), BF(''), BF('90% or more'), BF(''), BF('100%'), BF('80% or more'), BF('80% or more')]]
for i in range(6):
    T = tt_l[i]; rt = T['pa'] / T['exp'] if T.get('exp') else None
    rows.append(divrow([NN[i], nf(T.get('uc')), nf(T.get('s')), nf(T.get('exp')), nf(T.get('pa')), (pc(rt, 0), tone(rt, .9, .8)) if rt is not None else '–', pc(T['fe'] / T['pa'], 0) if T.get('pa') else '–', (pc(tr_(i), 0), tone(tr_(i), 1 - 1e-9, .8)), (pc(gT(i), 0), tone(gT(i), .8, .6)), (pc(fT(i), 0), tone(fT(i), .8, .6))], i))
table(sl, 0.5, 2.65, 8.9, ['District', 'UCs covered', 'Sessions', 'Expected', 'Attended', 'Attendance', 'Female participants', 'Teams trained (NEAP)', 'Teams with govt member', 'Teams with female member'], rows, [1.1, 0.75, 0.75, 0.8, 0.8, 0.9, 0.9, 0.95, 1.0, 1.0], row_h=0.34, head_h=0.55, size=10.5, head_size=9, zebra=False)
card(sl, 9.55, 2.65, 3.3, 2.95); card_title(sl, 9.55, 2.65, 3.3, 'Team training attendance', 'Benchmark 90%')
bar_chart(sl, 9.6, 3.3, 3.2, 2.25, NN, [('Attendance', [x['pa'] / x['exp'] if x.get('exp') else 0 for x in tt_l])], [C['gold']], fmt='0%', vmin=0.5, vmax=1.0, major=0.25, legend=False, lsize=8.5, gap=40, font=9)
lowtt = [NN[i] for i in range(5) if tt_l[i].get('exp') and tt_l[i]['pa'] / tt_l[i]['exp'] < .9]
callout(sl, 0.5, 5.8, 12.35, 0.8, [[(f'Team training attendance is {pc(tdv["pa"]/tdv["exp"],0)}' + (f' (below 90% in {", ".join(lowtt)})' if lowtt else ' (90% or more in every district)') + f'. Teams trained (NEAP) {pc(tr_(5),0)}; teams with a government accountable member {pc(gT(5),0)} and with a female member {pc(fT(5),0)}, against an 80% benchmark.', {'size': 12})]], 'Key message')

# ------------------------------------------------------------------ 19 MPQA
mr = d['mpqR']; MP = [L1, L2, d['CAMP']]; MPS = [S1, S2, CS]
sl = dk.slide(); header(dk, sl, 'Micro plan quality assessment (MPQA)', f'Last two campaigns compared with {CAMP}: UCs passed, intermediate and failed', 7, source=f'Source: MPQA, {S1}, {S2} and {CAMP}. Pass = micro plan score 90 or more; intermediate 70 to 89; fail below 70. Benchmark: every UC assessed passes. Desk review and field validation scores are averages over UCs assessed.')
for k, (r, sn, x0) in enumerate(zip(MP, MPS, (0.5, 4.65, 8.8))):
    w_ = 4.05 if k == 2 else 4.0; z = mr[r]
    card(sl, x0, 1.28, w_, 2.8); card_title(sl, x0, 1.28, w_, f'MPQA result by district, {sn}', f'{z[5]["n_uc"]} UCs assessed: {z[5]["pass"]} pass, {z[5]["int"]} intermediate, {z[5]["fail"]} fail')
    bar_chart(sl, x0 + 0.05, 1.95, w_ - 0.1, 2.1, N, [('Pass', [z[i]['pass'] for i in range(5)]), ('Intermediate', [z[i]['int'] for i in range(5)]), ('Fail', [z[i]['fail'] for i in range(5)])], [C['pass_'], C['watch'], C['fail']], stacked=True, fmt='0;;', lsize=9, gap=35, font=8.5)
rows = [[BF('Benchmark'), BF('All pass'), BF('90 or more'), BF('90 or more'), BF('90 or more')]]
for s_, r in zip(MPS, MP):
    a = mr[r][5]; rows.append([s_, f"{a['n_uc']} ({a['pass']} / {a['int']} / {a['fail']})", (f"{a['mp']:.1f}", tone(a['mp'], 90, 80)), (f"{a['ds']:.1f}", tone(a['ds'], 90, 80)), (f"{a['fv']:.1f}", tone(a['fv'], 90, 80))])
table(sl, 0.5, 4.3, 8.0, ['Division', 'UCs assessed (pass / int / fail)', 'Micro plan score', 'Desk review score', 'Field validation score'], rows, [1.3, 2.2, 1.5, 1.5, 1.6], row_h=0.36, head_h=0.5, size=10.5, head_size=9.5, zebra=False)
low = d['mpqLowR'][d['CAMP']]
lowtxt = ', '.join(f"{x['u'].title()} ({x['d'].title()}, {x['mp']:.1f})" for x in sorted(low, key=lambda x: x['mp'])) if low else 'none'
callout(sl, 8.7, 4.3, 4.15, 2.3, [[(f'{CS}: {mr[d["CAMP"]][5]["pass"]} of {mr[d["CAMP"]][5]["n_uc"]} UCs assessed so far passed. Below 90: {lowtxt}.', {'size': 12})]], 'UCs to improve', 'gold', size=12)

# ------------------------------------------------------------------ 19b MPQA issues
low = sorted(d['mpqLowR'][d['CAMP']], key=lambda x: x['mp']); lab = d['mpqi']
cnt = []
for k, it in enumerate(lab):
    vals = [x['s'][k] for x in low if x.get('s') and x['s'][k] is not None]
    cnt.append((it['l'], it['g'], sum(1 for v in vals if v < 100), len(vals), (sum(vals) / len(vals)) if vals else None))
cnt = sorted([c for c in cnt if c[2] > 0], key=lambda c: (-c[2], c[4]))
sl = dk.slide(); header(dk, sl, f'{CAMP} MPQA: reasons for intermediate and failed micro plans', f'{len(low)} UCs scored below 90; number of these UCs with a shortfall on each check', 7, source=f'Source: MPQA, {CAMP}. A shortfall is a score below 100 on that check. Desk = micro plan desk review; Field = field validation. Only checks with at least one shortfall are shown.')
card(sl, 0.5, 1.28, 8.0, 5.3); card_title(sl, 0.5, 1.28, 8.0, 'Issues found in intermediate and failed UCs', f'Number of the {len(low)} UCs with a shortfall (teal = desk review, gold = field validation)')
ch = bar_chart(sl, 0.55, 1.9, 7.9, 4.65, [c[0] for c in cnt], [('UCs with a shortfall', [c[2] for c in cnt])], [C['teal2']], kind='bar', fmt='0', vmin=0, vmax=len(low), major=1, legend=False, lsize=10, gap=35, font=9)
point_colors(ch, 0, [C['teal2'] if c[1] == 'Desk' else C['gold'] for c in cnt])
rows = [[x['u'].title(), N[D.index(x['d'])], (f"{x['mp']:.1f}", tone(x['mp'], 90, 70)), f"{x['ds']:.0f}", (f"{x['fv']:.0f}", tone(x['fv'], 90, 80))] for x in low]
table(sl, 8.7, 1.28, 4.15, ['UC', 'District', 'Score', 'Desk', 'Field'], rows, [1.4, 0.8, 0.65, 0.6, 0.6], row_h=0.34, head_h=0.38, size=10, head_size=9.5, align=['l', 'l', 'c', 'c', 'c'], zebra=False)
dsk = [c for c in cnt if c[1] == 'Desk']; fld = [c for c in cnt if c[1] == 'Field']
callout(sl, 8.7, 1.28 + 0.38 + 0.34 * len(low) + 0.2, 4.15, 5.3 - (0.38 + 0.34 * len(low) + 0.2), [[(f"Most common: {cnt[0][0].lower()} ({cnt[0][2]} of {len(low)} UCs)" + (f"; {cnt[1][0].lower()} ({cnt[1][2]})" if len(cnt) > 1 else '') + '.', {'size': 12})], [(f"Field validation is the weaker part: average field score {sum(x['fv'] for x in low)/len(low):.0f} against desk review {sum(x['ds'] for x in low)/len(low):.0f}." if sum(x['fv'] for x in low) < sum(x['ds'] for x in low) else f"Desk review is the weaker part: average desk score {sum(x['ds'] for x in low)/len(low):.0f} against field validation {sum(x['fv'] for x in low)/len(low):.0f}.", {'size': 12})]], 'Reasons in brief', 'gold', size=12)


# ------------------------------------------------------------------ 18 actions
sl = dk.slide(); header(dk, sl, f'Before {CAMP} starts on 12 December: gaps and support requested', 'Drawn from the readiness, training and campaign data. For discussion by the Task Force.', 7)
def vlist(key, thr, names=N, rdv=rd): return [(names[i], rdv[i]['v'][K.index(key)]) for i in range(5) if rdv[i]['v'][K.index(key)] < thr]
tr_low = vlist('team', 1); gv_low = vlist('govt', .8); fe_low = vlist('female', .8)
fmt_l = lambda L: ', '.join(f'{n} {pc(v,0)}' for n, v in sorted(L, key=lambda x: x[1]))
acl = [(N[i], ac[i]['g'] / ac[i]['aic']) for i in range(5) if ac[i]['g'] / ac[i]['aic'] < .8]
lowtr = [N[i] for i in range(5) if aic[i]['e'] and aic[i]['a'] / aic[i]['e'] < .9]
mpl = d['mpqLow']
gaps = [
    ('Complete team training', f"Teams trained: {fmt_l(tr_low) or 'all districts complete'}.", 'fail'),
    ('Government accountable members', f"Teams below 80%: {fmt_l(gv_low) or 'none'}. Government accountable AICs below 80%: {fmt_l(acl) or 'none'}.", 'fail'),
    ('Female team members', f"Teams with a female member below 80%: {fmt_l(fe_low) or 'none'}. Female AICs: {pc(ac[-1]['f']/ac[-1]['aic'],0)} of AICs (Orakzai has none).", 'fail'),
    ('AIC and UCMO training attendance', f"Attendance below 90% in {', '.join(lowtr) if lowtr else 'no district'} ({pc(ta['a']/ta['e'],0)} division-wide).", 'watch'),
    ('Micro plans', f"{len(mpl)} UCs scored below 90% on MPQA: " + ', '.join(f"{x['u'].title()}" for x in mpl) + ' (all Kohat).' if mpl else 'All UCs assessed passed MPQA.', 'watch'),
    ('Coverage and monitoring', f"{c2[-1]['low95']} UCs below 95% coverage in {S2} ({', '.join(N[i]+' '+str(c2[i]['low95']) for i in range(5) if c2[i]['low95'])}). " + (f"{len(d['lqFail'][L2])} UCs did not pass LQAS in {S2}." if d['lqFail'][L2] else ''), 'watch')]
for i, (t, s, tn) in enumerate(gaps):
    col = i % 2; row = i // 2; x = 0.5 + col * 6.2; y = 1.3 + row * 1.3
    card(sl, x, y, 6.0, 1.18); rect(sl, x, y, 0.09, 1.18, C['fail'] if tn == 'fail' else C['watch'])
    text(sl, x + 0.25, y + 0.08, 5.6, 0.3, t, 13.5, True, 'teal'); text(sl, x + 0.25, y + 0.4, 5.6, 0.75, s, 11, False, 'ink')
callout(sl, 0.5, 5.3, 12.35, 1.3, [[('Support requested from the Task Force: ', {'bold': True, 'size': 12.5}), ('nominate government staff to fill team and AIC positions where the share is below 80%; recruit women team members in ' + (', '.join(f_low) or 'districts below 80%') + ' and more women AICs division-wide; support remaining trainings before 12 December; and review UCs below 95% coverage with the district administrations.', {'size': 12.5})]], 'Proposed actions', 'teal')

# ------------------------------------------------------------------ backup slides
sl = dk.slide(); rect(sl, 0, 0, W, H, C['teal'])
rect(sl, 0.9, 2.6, 0.1, 1.6, C['gold'])
text(sl, 1.2, 2.5, 10, 1.0, 'Backup slides', 48, True, 'white')
text(sl, 1.2, 3.55, 10.5, 1.0, ['Union councils below 95% coverage, by campaign', 'Poorly covered and missed areas found by ICM', 'ICM maps: poorly covered and missed areas by UC'], 18, False, 'A9D8CF', spacing=4)
rect(sl, 0, H - 0.22, W, 0.22, C['gold'])
for S, L, c in ((S1, L1, c1), (S2, L2, c2)):
    lu = d['lowUC'][L]; half = (len(lu) + 1) // 2
    sl = dk.slide(); header(dk, sl, f'Backup: UCs below 95% coverage, {S}', f'{len(lu)} union councils, lowest coverage first; same-day coverage = recorded missed children covered on the day', 4, source='Source: control room data. Benchmark: coverage 95% or more and same-day coverage 40% or more in every UC.')
    for k, part in enumerate((lu[:half], lu[half:])):
        rows = [[BF('Benchmark'), BF(''), BF(''), BF('95% or more'), BF('40% or more')]]
        for u in part:
            rows.append([u['u'].title(), N[D.index(u['d'])], nf(u['tg']), (pc(u['cov'], 0), tone(u['cov'], .95, .9)), (pc(u['sd'], 0), tone(u['sd'], .4, .3)) if u['sd'] is not None else '–'])
        table(sl, 0.5 + k * 6.25, 1.28, 6.1, ['Union council', 'District', 'Target', 'Coverage', 'Covered same day'], rows, [2.1, 1.1, 0.9, 1.0, 1.2], row_h=0.36, head_h=0.4, size=10.5, head_size=10, align=['l', 'l', 'c', 'c', 'c'], zebra=False)
iu1, iu2 = d['icmUC'][L1], d['icmUC'][L2]
sl = dk.slide(); header(dk, sl, f'Backup: ICM poorly covered and missed areas, {S1} and {S2}', 'Areas found by independent monitors where children were poorly covered or missed', 4, source='Source: ICM data. A poorly covered area is one where some children were left unvaccinated; a missed area is one where the team did not work. Lists show the UCs with most missed areas, then poorly covered areas.')
rows = [[BF('Benchmark'), BF(''), BF('0'), BF('0'), BF('0')]]
for i in range(6):
    for S, ic, iu in ((S1, i1, iu1), (S2, i2, iu2)):
        nuc = len(iu) if i == 5 else sum(1 for x in iu if x['d'] == D[i])
        cells = [NN[i], S, nf(ic[i]['poor']), nf(ic[i]['miss']), str(nuc)]
        if i == 5: cells = [(x, DIVF) for x in cells]
        rows.append(cells)
table(sl, 0.5, 1.28, 5.3, ['District', 'Campaign', 'Poorly covered areas', 'Missed areas', 'UCs affected'], rows, [1.2, 0.9, 1.1, 1.0, 1.0], row_h=0.305, head_h=0.5, size=10.5, head_size=9.5, align=['l', 'l', 'c', 'c', 'c'], zebra=False)
for k, (S, iu) in enumerate(((S1, iu1), (S2, iu2))):
    top = sorted(iu, key=lambda x: (-x['ma'], -x['pa']))[:11]
    rows = [[x['u'].title(), N[D.index(x['d'])], str(x['pa']), str(x['ma'])] for x in top]
    text(sl, 6.0 + k * 3.45, 1.28, 3.3, 0.3, f'{S}: top UCs', 12.5, True, 'teal')
    table(sl, 6.0 + k * 3.45, 1.62, 3.3, ['Union council', 'District', 'Poor', 'Missed'], rows, [1.35, 0.85, 0.5, 0.65], row_h=0.34, head_h=0.38, size=9.5, head_size=9.5, align=['l', 'l', 'c', 'c'], zebra=False)

import math, pcr3
for kind, lab in (('pa', 'poorly covered areas'), ('ma', 'missed areas')):
    key = kind; camps = [L1, L2]
    data, rows = pcr3.icm_rows_blocked('ALL', camps, key)
    ttl_ = f'Backup: UCs with {lab}, {S1} and {S2}'
    sl = dk.slide(); header(dk, sl, ttl_, 'Spot colour = campaign; number in the spot = areas found; bigger spot = more areas. UCs are grouped by district', 4, source='Source: ICM data. Areas = clusters found by independent monitors; most areas first within each district. – = not listed in that campaign.')
    if not rows:
        callout(sl, 0.6, 1.5, 12.1, 1.0, [[(f'No {lab} were recorded in the two campaigns.', {'size': 14})]], 'ICM', 'pass'); continue
    fn, ratio = pcr3.icm_map('ALL', camps, kind, data)
    mw = min(5.3, 4.85 * ratio); mh = mw / ratio
    sl.shapes.add_picture(fn, Inches(0.45), Inches(1.3), Inches(mw), Inches(mh))
    lx = 0.5; ly = 1.3 + mh + 0.08
    for ci, c in enumerate(camps):
        rect(sl, lx, ly + 0.04, 0.16, 0.16, pcr3.ICOL[ci][1:], shape=MSO_SHAPE.OVAL)
        text(sl, lx + 0.22, ly - 0.01, 1.4, 0.3, c.replace(' 2026', ''), 10.5, False, 'muted'); lx += 1.45
    x0 = 0.45 + mw + 0.3; w = 12.9 - x0
    text(sl, x0, 1.25, w, 0.45, f'{len(rows)} UCs: ' + ', '.join(f'{c.replace(" 2026", "")} {sum(x[key] for x in data[c])} areas in {len(data[c])} UCs' for c in camps), 11, True, 'teal')
    per = 16
    pcr3.icm_panels(sl, x0, 1.75, w, rows[:per * 2], camps, 'ALL', per, 2, allrows=rows, total=len(rows) <= per * 2)
    rest = rows[per * 2:]; n = 0
    while rest:
        n += 1; sl2 = dk.slide(); header(dk, sl2, ttl_ + f' (continued {n})', 'UCs grouped by district, most areas first', 4, source='Source: ICM data. – = not listed in that campaign.')
        chunk = rest[:60]; rest = rest[60:]
        pcr3.icm_panels(sl2, 0.45, 1.3, 12.4, chunk, camps, 'ALL', 20, 3, rh=0.235, allrows=rows, total=not rest)

os.makedirs(os.path.join(HERE, 'out'), exist_ok=True)
out = os.path.join(HERE, 'out', 'Divisional_Task_Force_Meeting.pptx'); dk.save(out)
open(os.path.join(ROOT, 'decks', 'ALL_dtf.pptx.txt'), 'w').write(base64.b64encode(open(out, 'rb').read()).decode())
print('saved', out, dk.n, 'slides')

