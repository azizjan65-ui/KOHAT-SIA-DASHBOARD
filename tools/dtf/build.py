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
text(sl, 1.2, 5.25, 10.5, 0.4, f'Briefing prepared {TODAY}  ·  {CS} begins 12 December 2026', 13, False, 'A9D8CF', italic=True)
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


# ------------------------------------------------------------------ 7 recent cases per district
import datetime as _dt
rc = json.load(open(os.path.join(HERE, 'maps', 'recent_cases.json')))
sl = dk.slide(); header(dk, sl, 'Most recent polio case in each district', 'Red = confirmed WPV1, orange = polio-compatible; the number on the spot is the year of onset', 2, source='Source: EOC confirmed and compatible case list and UC boundaries. RI = routine immunization OPV doses; SIA = doses received in campaigns.')
ih = 5.3; iw = ih * 1.4329
sl.shapes.add_picture(os.path.join(HERE, 'maps', 'recent_cases.png'), Inches(0.5), Inches(1.28), Inches(iw), Inches(ih))
mon = lambda s: _dt.datetime.strptime(s, '%d-%m-%Y').strftime('%-d %b %Y')
cx = 0.5 + iw + 0.2; cw = W - cx - 0.48
for i in range(5):
    y = 1.28 + i * 1.06; c = rc.get(str(i))
    if c:
        w_ = c['cls'] == 'WPV1'; col = 'fail' if w_ else 'watch'
        card(sl, cx, y, cw, 0.98); rect(sl, cx, y, 0.09, 0.98, C[col])
        text(sl, cx + 0.22, y + 0.05, cw - 1.5, 0.3, f"{N[i]}  ·  {c['ucn'].title()} UC", 13, True, 'teal')
        b = rect(sl, cx + cw - 1.3, y + 0.08, 1.18, 0.28, C['fail_s'] if w_ else C['watch_s'], shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.3); shape_text(b, f"{c['cls']} {c['year']}", 10, True, col)
        text(sl, cx + 0.22, y + 0.38, cw - 0.35, 0.58, [[(f"Tehsil {c['teh'].title()}  ·  onset {mon(c['onset'])}", {})], [(f"{c['epid']}  ·  {c['age']} months, {'male' if c['sex']=='M' else 'female'}  ·  RI {c['ri']}, SIA {c['sia']} doses", {})]], 10.5, False, 'ink', spacing=1)
    else:
        card(sl, cx, y, cw, 0.98, 'F7FAF9'); rect(sl, cx, y, 0.09, 0.98, C['pass_'])
        text(sl, cx + 0.22, y + 0.05, cw - 0.4, 0.3, f"{N[i]}", 13, True, 'teal'); text(sl, cx + 0.22, y + 0.4, cw - 0.4, 0.5, 'No polio case recorded (confirmed or compatible).', 11, False, 'muted')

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


# ------------------------------------------------------------------ 9 coverage (district-wise)
c1 = d['cov'][L1]; c2 = d['cov'][L2]
BF = lambda t: (t, {'fill': C['mint'], 'color': 'teal', 'bold': True})
DIVF = {'fill': 'E4EEEC', 'bold': True}
def divc(v, o=None):
    o = dict(o or {}); o.setdefault('bold', True); return (v, o)
sl = dk.slide(); header(dk, sl, f'Last two campaigns: coverage, {S1} and {S2}', 'Children covered as a share of the target, district-wise', 4, source='Source: control room data entered by UC. Same-day coverage = recorded missed children covered on the day. UCs below 40% are counted among UCs with missed children recorded.')
rows = [[BF('Benchmark'), BF(''), BF(''), BF(''), BF(''), BF('95% or more'), BF('0'), BF('0')]]
for i in range(6):
    for S, c in ((S1, c1), (S2, c2)):
        a = c[i]; dv = i == 5
        cells = [NN[i] if True else '', S, nf(a['n']), nf(a['tg']), nf(a['cv']), (pc(a['cov']), tone(a['cov'], .95, .9)), (str(a['low95']), tone(a['low95'], 0, hi=False)), (str(a['low40']), tone(a['low40'], 0, hi=False))]
        if dv: cells = [(x[0], {**x[1], 'fill': x[1].get('fill') or 'E4EEEC', 'bold': True}) if isinstance(x, tuple) else (x, DIVF) for x in cells]
        rows.append(cells)
table(sl, 0.5, 1.28, 8.5, ['District', 'Campaign', 'UCs', 'Target children', 'Children covered', 'Coverage', 'UCs below 95%', 'UCs below 40% same-day'], rows, [1.15, 0.85, 0.5, 1.05, 1.05, 0.95, 0.95, 1.1], row_h=0.285, head_h=0.5, size=10, head_size=9.5, align=['l', 'l', 'c', 'c', 'c', 'c', 'c', 'c'], zebra=False)
card(sl, 9.2, 1.28, 3.65, 4.25); card_title(sl, 9.2, 1.28, 3.65, 'Coverage by district', 'Benchmark 95%')
bar_chart(sl, 9.25, 1.95, 3.55, 3.55, NN, [(S1, [x['cov'] for x in c1]), (S2, [x['cov'] for x in c2])], [C['grey'], C['teal2']], kind='bar', fmt='0.0%', vmin=0.9, vmax=1.0, major=0.05, lsize=8.5, gap=40, overlap=-5, font=9)
a1, a2 = c1[-1], c2[-1]
worst = max(range(5), key=lambda i: c2[i]['low95'])
callout(sl, 0.5, 5.9, 12.35, 0.75, [[(f'Division coverage moved from {pc(a1["cov"])} to {pc(a2["cov"])}. UCs below 95% went from {a1["low95"]} to {a2["low95"]} ({N[worst]} has {c2[worst]["low95"]}); UCs below 40% same-day coverage went from {a1["low40"]} to {a2["low40"]}. The UCs below 95% are listed in the backup slides.', {'size': 12})]], 'Key message', 'teal' if a2['cov'] >= .95 else 'fail')

# ------------------------------------------------------------------ 10 missed children
sm1 = d['sm'][L1]; sm2 = d['sm'][L2]
sl = dk.slide(); header(dk, sl, f'Last two campaigns: missed children, {S1} and {S2}', 'Missed children recorded, covered later, and still missed, district-wise', 4, source='Covered missed = recorded missed children covered on the same day or on the catch-up day. Still missed = recorded missed not covered. Source: control room data.')
rows = [[BF('Benchmark'), BF(''), BF(''), BF(''), BF('95% or more'), BF('0.75% or less'), BF('5% or less')]]
for i in range(6):
    for S, c, sm in ((S1, c1, sm1), (S2, c2, sm2)):
        a = c[i]; s_ = sm[i]['sm']; mc = a['cm'] / a['rm'] if a['rm'] else None; st = s_ / a['tg'] if a['tg'] else None; sr = s_ / a['rm'] if a['rm'] else None
        cells = [NN[i], S, nf(a['rm']), nf(a['cm']), (pc(mc), tone(mc, .95, .9)) if mc is not None else '–', (pc(st, 2), tone(st, .0075, .01, hi=False)) if st is not None else '–', (pc(sr), tone(sr, .05, .1, hi=False)) if sr is not None else '–']
        if i == 5: cells = [(x[0], {**x[1], 'fill': x[1].get('fill') or 'E4EEEC', 'bold': True}) if isinstance(x, tuple) else (x, DIVF) for x in cells]
        rows.append(cells)
table(sl, 0.5, 1.28, 8.7, ['District', 'Campaign', 'Missed children recorded', 'Covered missed (same day + catch-up)', 'Covered missed %', 'Still missed against target', 'Still missed against recorded'], rows, [1.15, 0.85, 1.2, 1.6, 1.05, 1.15, 1.2], row_h=0.285, head_h=0.6, size=10, head_size=9.5, align=['l', 'l', 'c', 'c', 'c', 'c', 'c'], zebra=False)
card(sl, 9.4, 1.28, 3.45, 4.35); card_title(sl, 9.4, 1.28, 3.45, 'Covered the same day', 'Benchmark 40%')
bar_chart(sl, 9.45, 1.95, 3.35, 3.65, NN, [(S1, [x['sd'] for x in c1]), (S2, [x['sd'] for x in c2])], [C['grey'], C['teal2']], kind='bar', fmt='0%', vmin=0, vmax=0.8, major=0.2, lsize=8.5, gap=40, overlap=-5, font=9)
b1, b2 = sm1[5]['sm'], sm2[5]['sm']
mc1 = a1['cm'] / a1['rm']; mc2 = a2['cm'] / a2['rm']
callout(sl, 0.5, 5.9, 12.35, 0.75, [[(f'In {S2}, {nf(a2["rm"])} children were recorded missed and {pc(mc2)} were covered (benchmark 95%; {pc(mc1)} in {S1}). Still missed: {nf(b2)} children, {pc(b2/a2["tg"],2)} of the target (benchmark 0.75% or less) and {pc(b2/a2["rm"])} of recorded missed (benchmark 5% or less). {S1}: {nf(b1)}.', {'size': 12})]], 'Key message')

# ------------------------------------------------------------------ 11 ICM
i1 = d['icm'][L1]; i2 = d['icm'][L2]
sl = dk.slide(); header(dk, sl, f'Last two campaigns: ICM, {S1} and {S2}', 'Independent campaign monitoring, district-wise', 4, source='Recall = children vaccinated (by recall) ÷ children seen. FM seen = finger-marked children ÷ children checked. Counts are children (NT, TVBMC) and areas (poorly covered, missed); areas by UC are in the backup slides.')
rows = [[BF('Benchmark'), BF(''), BF(''), BF(''), BF('90% or more'), BF('95% or more'), BF('0'), BF('0'), BF('0'), BF('0')]]
for i in range(6):
    for S, ic in ((S1, i1), (S2, i2)):
        a = ic[i]
        cells = [NN[i], S, nf(a['cl']), nf(a['seen']), (pc(a['rec']), tone(a['rec'], .9, .85)), (pc(a['fmp']), tone(a['fmp'], .95, .9)), nf(a['nt']), nf(a['tv']), nf(a['poor']), nf(a['miss'])]
        if i == 5: cells = [(x[0], {**x[1], 'fill': x[1].get('fill') or 'E4EEEC', 'bold': True}) if isinstance(x, tuple) else (x, DIVF) for x in cells]
        rows.append(cells)
table(sl, 0.5, 1.28, 12.35, ['District', 'Campaign', 'Clusters', 'Children seen', 'Recall', 'FM seen', 'NT', 'TVBMC', 'Poorly covered areas', 'Missed areas'], rows, [1.4, 1.0, 0.9, 1.2, 1.0, 1.0, 0.9, 0.9, 1.4, 1.2], row_h=0.285, head_h=0.42, size=10, head_size=10, align=['l', 'l'] + ['c'] * 8, zebra=False)
j1, j2 = i1[5], i2[5]
lowr = [NN[i] for i in range(5) if i2[i]['rec'] is not None and i2[i]['rec'] < .9]
callout(sl, 0.5, 5.78, 12.35, 0.88, [[('NT = No Team (the team did not visit the child). TVBMC = Team Visited but Missed the Child.', {'size': 11, 'bold': True})], [(f'Division recall {pc(j1["rec"])} in {S1} and {pc(j2["rec"])} in {S2}; FM seen {pc(j2["fmp"])}.' + (f' Recall below 90%: {", ".join(lowr)}.' if lowr else ' Recall is above 90% in every district.') + f' {S2}: {nf(j2["nt"])} children not visited (NT), {nf(j2["tv"])} missed by a visiting team (TVBMC), {nf(j2["poor"])} poorly covered and {nf(j2["miss"])} missed areas.', {'size': 11.5})]], 'Key message')

# ------------------------------------------------------------------ 12 LQAS
m1 = d['ms'][L1]; m2 = d['ms'][L2]
la, lb = c1[5], c2[5]
sl = dk.slide(); header(dk, sl, 'Post campaign activities: LQAS', f'Lot quality assurance sampling, {S1} and {S2}', 4, source='LQAS: one lot per sampled UC (pass, intermediate, fail). Benchmark: every lot passes. The LQAS files have no Orakzai lots in SNID Sep. Missed children are those found unvaccinated in the sampled lots.')
for k, (S, c, x0) in enumerate(((S1, c1, 0.5), (S2, c2, 6.75))):
    card(sl, x0, 1.28, 6.1, 2.55); card_title(sl, x0, 1.28, 6.1, f'LQAS result by district, {S}', f'{c[5]["lqn"]} lots sampled: {c[5]["lqP"]} passed, {c[5]["lqI"]} intermediate, {c[5]["lqF"]} failed')
    bar_chart(sl, x0 + 0.1, 1.95, 5.9, 1.85, N, [('Pass', [x['lqP'] for x in c[:5]]), ('Intermediate', [x['lqI'] for x in c[:5]]), ('Fail', [x['lqF'] for x in c[:5]])], [C['pass_'], C['watch'], C['fail']], stacked=True, fmt='0;;', lsize=10, gap=40, font=9.5)
fl = [(S, x) for S, r in ((S1, L1), (S2, L2)) for x in d['lqFail'][r]]
rows = [[BF('Benchmark'), BF('All lots pass'), BF(''), BF(''), BF(''), BF('0')]]
for S, x in fl:
    rows.append([S, x['u'].title(), N[D.index(x['d'])], x['t'].title(), (x['lq'], {'fill': C['fail_s'] if x['lq'] == 'Fail' else C['watch_s'], 'color': 'fail' if x['lq'] == 'Fail' else 'watch', 'bold': True}), nf(x['lm'])])
table(sl, 0.5, 4.0, 7.3, ['Campaign', 'UC not passed', 'District', 'Tehsil', 'Result', 'Missed children'], rows, [1.0, 1.55, 0.9, 1.5, 1.0, 1.0], row_h=0.3, head_h=0.38, size=10, head_size=9.5, align=['l', 'l', 'l', 'l', 'c', 'c'], zebra=False)
R = [('Child away', 'l1'), ('Refused', 'l2'), ('Team missed child', 'l3'), ('Team did not visit', 'l4'), ('Newborn', 'l5'), ('Newly arrived or migrant', 'l6'), ('Total missed children', 'lm')]
q1 = d['lqm'][L1][5]; q2 = d['lqm'][L2][5]
rows = [[nm, nf(q1[k]), nf(q2[k])] for nm, k in R]
table(sl, 8.0, 4.0, 4.85, ['Missed children by reason', S1, S2], rows, [2.6, 1.0, 1.0], row_h=0.3, head_h=0.38, size=10, head_size=9.5, bold_last=True)

# ------------------------------------------------------------------ 13 market survey
sl = dk.slide(); header(dk, sl, 'Post campaign activities: market survey', f'Children checked for a finger mark at markets, health facilities and other sites, {S1} and {S2}', 4, source='Market survey has no programme benchmark; the working benchmark used here is 5% or less of children checked without a finger mark (watch 5 to 10%, above 10% fails). Source: market survey data.')
mf = lambda a: a['miss'] / a['chk'] if a['chk'] else None
rows = [[BF('Working benchmark'), BF(''), BF(''), BF('5% or less'), BF(''), BF(''), BF('5% or less')]]
for i in range(6):
    a, b = m1[i], m2[i]
    cells = [NN[i], nf(a['chk']), nf(a['miss']), (pc(mf(a)), tone(mf(a), .05, .1, hi=False)) if mf(a) is not None else '–', nf(b['chk']), nf(b['miss']), (pc(mf(b)), tone(mf(b), .05, .1, hi=False)) if mf(b) is not None else '–']
    if i == 5: cells = [(x[0], {**x[1], 'fill': x[1].get('fill') or 'E4EEEC', 'bold': True}) if isinstance(x, tuple) else (x, DIVF) for x in cells]
    rows.append(cells)
table(sl, 0.5, 1.28, 7.3, ['District', f'{S1}\nChecked', f'{S1}\nNo mark', f'{S1}\nNo mark %', f'{S2}\nChecked', f'{S2}\nNo mark', f'{S2}\nNo mark %'], rows, [1.5, 0.95, 0.95, 0.95, 0.95, 0.95, 0.95], row_h=0.32, head_h=0.55, size=10.5, head_size=9.5, zebra=False)
card(sl, 8.0, 1.28, 4.85, 3.2); card_title(sl, 8.0, 1.28, 4.85, 'Children with a finger mark', 'Marked ÷ checked')
bar_chart(sl, 8.05, 1.95, 4.75, 2.5, NN, [(S1, [1 - mf(x) if mf(x) is not None else 0 for x in m1]), (S2, [1 - mf(x) if mf(x) is not None else 0 for x in m2])], [C['grey'], C['teal2']], fmt='0%', vmin=0.8, vmax=1.0, major=0.05, lsize=8.5, gap=40, overlap=-5, font=9)
MR = [('Team did not visit', 'nov'), ('Team missed child', 'tmc'), ('Child away', 'away'), ('Refused', 'ref'), ('Other', 'oth')]
t1, t2 = m1[5], m2[5]
rows = [[nm, nf(t1[k]), pc(t1[k] / t1['miss'], 0) if t1['miss'] else '–', nf(t2[k]), pc(t2[k] / t2['miss'], 0) if t2['miss'] else '–'] for nm, k in MR] + [['Total without a finger mark', nf(t1['miss']), '100%', nf(t2['miss']), '100%']]
table(sl, 0.5, 4.4, 7.3, ['Why the child was not marked', f'{S1} children', f'{S1} share', f'{S2} children', f'{S2} share'], rows, [2.7, 1.1, 1.0, 1.1, 1.0], row_h=0.275, head_h=0.36, size=10.5, head_size=9.5, bold_last=True)
top = max(MR, key=lambda x: t2[x[1]])
callout(sl, 8.0, 4.65, 4.85, 1.85, [[(f'{S2}: {pc(1-mf(t2))} of {nf(t2["chk"])} children checked had a finger mark; {nf(t2["miss"])} did not ({pc(mf(t2))}, against {pc(mf(t1))} in {S1}). The most common reason was "{top[0].lower()}" ({nf(t2[top[1]])} children).', {'size': 12})]], 'Key message')

# ------------------------------------------------------------------ 12 surveillance
tb = d['sv']['sv-sc'][0]['t']; trend = d['sv']['sv-sc'][1]['t']
sl = dk.slide(); header(dk, sl, 'AFP surveillance: main indicators by district, 2026', 'Year to date, rates annualised to a full year', 5, source=f'Source: EDCS line list, {d["surv"].get("asof","")[:0]}{G["asof"][:0]}data as of 26 Nov 2026. Rates per 100,000 children under 15. Green meets the benchmark, red does not.')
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
table(sl, 0.5, 1.28, 12.35, hdr, [bench] + rows, [1.5, 0.8, 0.9, 0.95, 0.95, 0.85, 1.0, 1.05, 1.1, 0.8, 0.95, 1.0], row_h=0.375, head_h=0.55, size=12, head_size=10.5, bold_last=True)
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
sl = dk.slide(); header(dk, sl, 'Environmental surveillance: sites and catchments', 'Four sewage collection sites and their catchment union councils', 6, source=f'Source: National ES results file (data to {G["asof"][:0]}Sep 2026); site list reviewed June 2026. Red catchment UCs are the drainage areas of each site.')
ih = 4.55; iw = ih * 1392 / 738
sl.shapes.add_picture(os.path.join(HERE, 'maps', 'es_map.jpg'), Inches(0.5), Inches(1.28), Inches(iw), Inches(ih))
x0 = 0.5 + iw + 0.2
y26 = [r for r in es if r[2].startswith('2026')]; wp26 = sum(int(r[8]) for r in y26); n26 = sum(int(r[3]) for r in y26)
kpi(sl, x0, 1.28, W - x0 - 0.48, 1.05, '4', 'ES sites', 'Hangu, Karak, Kohat, Kurram')
kpi(sl, x0, 2.43, W - x0 - 0.48, 1.05, str(n26), 'Samples in 2026', 'data to September')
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
    if 'WPV1' in v or 'VDPV' in v: return (v, {'fill': C['fail'], 'color': 'white', 'bold': True, 'size': 8.5})
    if v.startswith('Not'): return ('n/c', {'fill': 'E7ECEB', 'color': 'muted', 'size': 8.5})
    if v == 'NVI': return ('NVI', {'fill': 'E7ECEB', 'color': 'muted', 'size': 8.5})
    if 'SL' in v and 'NPEV' in v: return (v, {'fill': '9AD6B8', 'color': 'ink', 'size': 8.5})
    if 'NPEV' in v: return (v, {'fill': 'BFE5DC', 'color': 'ink', 'size': 8.5})
    return (v, {'fill': C['pass_s'], 'color': 'ink', 'size': 8.5})
byk = {}
for r in mt[1:]:
    site, yr = r[0].rsplit(' - ', 1); byk[(yr, site_dist[site])] = r[1:]
rows = []
for yr in ['2024', '2025', '2026']:
    for dn in DORD:
        v = byk.get((yr, dn), [''] * 12)
        rows.append([(yr, {'bold': True, 'fill': C['mint'], 'color': 'teal', 'align': 'c'}), (dn, {'bold': True})] + [cellfor(x) for x in v])
table(sl, 0.5, 1.28, 12.35, ['Year', 'District'] + ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], rows, [0.7, 1.05] + [0.85] * 12, row_h=0.385, head_h=0.34, size=8.5, head_size=10, zebra=False)
sites = {}
for r in es: sites[r[1]] = r[0]
text(sl, 0.5, 6.3, 12.35, 0.4, 'ES sites:  ' + '   ·   '.join(f'{k}: {sites[k]}' for k in DORD if k in sites), 10.5, False, 'muted')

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
table(sl, 0.5, 1.28, 8.6, ['Group', 'Requirement', 'Benchmark'] + NN, rows, [1.25, 2.9, 0.9] + [0.75] * 6, row_h=0.375, head_h=0.4, size=10.5, head_size=10, zebra=False, align=['l', 'l'] + ['c'] * 7, first_bold=True)
v = lambda k: rd[5]['v'][K.index(k)]
tt_low = sorted(range(5), key=lambda i: rd[i]['v'][K.index('team')])[:3]
g_ok = [N[i] for i in range(5) if rd[i]['v'][K.index('govt')] >= .8]; f_low = [N[i] for i in range(5) if rd[i]['v'][K.index('female')] < .8]
rows_side = [
    f"Teams trained: {pc(v('team'),0)} division-wide (lowest: " + ', '.join(f"{N[i]} {pc(rd[i]['v'][K.index('team')],0)}" for i in tt_low) + ').',
    f"Teams with a government accountable member: {pc(v('govt'),0)} against an 80% benchmark; " + (('met only by ' + ', '.join(g_ok) + '.') if g_ok else 'met by no district.'),
    f"Teams with a female member: {pc(v('female'),0)}; below 80% in {', '.join(f_low) if f_low else 'no district'}.",
    f"AICs trained {pc(v('aic'),0)} and micro plans field validated {pc(v('fv'),1)}."]
callout(sl, 9.3, 1.28, 3.55, 5.0, [[(t, {'size': 12})] for t in rows_side], 'What needs attention', 'fail', size=12)


# ------------------------------------------------------------------ 18 AIC/UCMO and team trainings
aic = d['aict']; ta = aic[-1]; ttd = {x['nm']: x for x in d['tt']}; tdv = ttd['DIVISION']; ac = d['aicc']
tt_l = [ttd[k] for k in D] + [tdv]
sl = dk.slide(); header(dk, sl, f'{CAMP} pre-campaign status: AIC, UCMO and team trainings', 'Monitored training sessions, attendance and participants', 7, source=f'Source: AIC/UCMO training monitoring, team training monitoring and NEAP, {CAMP}. Attendance benchmark 90%; government accountable and female benchmark 80%. Figures cover sessions monitored so far.')
ks = [(nf(ta['sess']), 'AIC/UCMO sessions', 'monitored', None), (pc(ta['a'] / ta['e'], 0), 'AIC/UCMO attendance', f"{nf(ta['a'])} of {nf(ta['e'])} expected", 'pass' if ta['a'] / ta['e'] >= .9 else 'fail'), (nf(tdv['s']), 'Team training sessions', 'monitored', None), (pc(tdv['pa'] / tdv['exp'], 0), 'Team training attendance', f"{nf(tdv['pa'])} of {nf(tdv['exp'])} expected", 'pass' if tdv['pa'] / tdv['exp'] >= .9 else 'fail'), (pc(tdv['fe'] / tdv['pa'], 0), 'Female team participants', 'of those attending', None)]
for i, (v, l, s, tn) in enumerate(ks): kpi(sl, 0.5 + i * 2.5, 1.28, 2.35, 1.25, v, l, s, tone=tn)
rows = [[BF('Benchmark'), BF(''), BF(''), BF('90% or more'), BF(''), BF(''), BF(''), BF('90% or more'), BF('')]]
for i in range(6):
    A = aic[i]; T = tt_l[i]
    ra = A['a'] / A['e'] if A['e'] else None; rt = T['pa'] / T['exp'] if T.get('exp') else None
    cells = [NN[i], nf(A['sess']), nf(A['e']), nf(A['a']), (pc(ra, 0), tone(ra, .9, .8)) if ra is not None else '–', nf(T.get('s')), nf(T.get('exp')), nf(T.get('pa')), (pc(rt, 0), tone(rt, .9, .8)) if rt is not None else '–']
    if i == 5: cells = [(x[0], {**x[1], 'fill': x[1].get('fill') or 'E4EEEC', 'bold': True}) if isinstance(x, tuple) else (x, DIVF) for x in cells]
    rows.append(cells)
rows[0] = [BF('Benchmark'), BF(''), BF(''), BF(''), BF('90% or more'), BF(''), BF(''), BF(''), BF('90% or more')]
table(sl, 0.5, 2.7, 7.7, ['District', 'AIC/UCMO sessions', 'Expected', 'Attended', 'Attendance', 'Team sessions', 'Expected', 'Attended', 'Attendance'], rows, [1.2, 0.9, 0.85, 0.85, 0.95, 0.85, 0.85, 0.85, 0.95], row_h=0.34, head_h=0.5, size=10.5, head_size=9.5, zebra=False)
rows = [[BF('Benchmark'), BF('80% or more'), BF('80% or more'), BF('80% or more'), BF('80% or more')]]
rdv = d['rdy']; Kx = d['rdyKeys']
for i in range(6):
    gA = ac[i]['g'] / ac[i]['aic'] if ac[i]['aic'] else None; fA = ac[i]['f'] / ac[i]['aic'] if ac[i]['aic'] else None
    gT = rdv[i]['v'][Kx.index('govt')]; fT = rdv[i]['v'][Kx.index('female')]
    cells = [NN[i]] + [(pc(v, 0), tone(v, .8, .6)) if v is not None else '–' for v in (gA, gT, fA, fT)]
    if i == 5: cells = [(x[0], {**x[1], 'fill': x[1].get('fill') or 'E4EEEC', 'bold': True}) if isinstance(x, tuple) else (x, DIVF) for x in cells]
    rows.append(cells)
card_title_y = 2.7
table(sl, 8.4, 2.7, 4.45, ['Composition', 'Govt AICs', 'Govt teams', 'Female AICs', 'Female teams'], rows, [1.2, 0.8, 0.85, 0.85, 0.85], row_h=0.34, head_h=0.5, size=10.5, head_size=9, zebra=False)
lowtr = [NN[i] for i in range(5) if aic[i]['e'] and aic[i]['a'] / aic[i]['e'] < .9]
lowtt = [NN[i] for i in range(5) if tt_l[i].get('exp') and tt_l[i]['pa'] / tt_l[i]['exp'] < .9]
callout(sl, 0.5, 5.75, 12.35, 0.85, [[(f'AIC/UCMO training attendance is {pc(ta["a"]/ta["e"],0)}' + (f' (below 90% in {", ".join(lowtr)})' if lowtr else ' (90% or more in every district)') + f'; team training attendance is {pc(tdv["pa"]/tdv["exp"],0)}' + (f' (below 90% in {", ".join(lowtt)})' if lowtt else ' (90% or more in every district)') + '. Orakzai team training has not been monitored yet. Government accountable and female members are shown for AICs and for mobile teams.', {'size': 12})]], 'Key message')

# ------------------------------------------------------------------ 19 MPQA
mr = d['mpqR']; MP = [L1, L2, d['CAMP']]; MPS = [S1, S2, CS]
sl = dk.slide(); header(dk, sl, 'Micro plan quality assessment (MPQA)', f'Last two campaigns compared with {CAMP}', 7, source=f'Source: MPQA, {S1}, {S2} and {CAMP}. Pass = micro plan score 90 or more; intermediate 70 to 89; fail below 70. Desk review and field validation scores are averages over UCs assessed.')
rows = [[BF('Benchmark')] + [BF('90 or more'), BF('All pass')] * 3]
for i in range(6):
    cells = [NN[i]]
    for r in MP:
        a = mr[r][i]
        cells += [(f"{a['mp']:.1f}", tone(a['mp'], 90, 80)) if a['n_uc'] else '–', f"{a['pass']} / {a['int']} / {a['fail']}" if a['n_uc'] else '–']
    if i == 5: cells = [(x[0], {**x[1], 'fill': x[1].get('fill') or 'E4EEEC', 'bold': True}) if isinstance(x, tuple) else (x, DIVF) for x in cells]
    rows.append(cells)
hdr = ['District'] + sum([[f'{s}\nAverage score', f'{s}\nPass / Int / Fail'] for s in MPS], [])
table(sl, 0.5, 1.28, 8.0, hdr, rows, [1.3] + [1.0, 1.2] * 3, row_h=0.335, head_h=0.55, size=10.5, head_size=9, zebra=False)
card(sl, 8.7, 1.28, 4.15, 3.35); card_title(sl, 8.7, 1.28, 4.15, 'Average micro plan score', 'Benchmark 90')
bar_chart(sl, 8.75, 1.95, 4.05, 2.65, NN, [(s, [mr[r][i]['mp'] or 0 for i in range(6)]) for s, r in zip(MPS, MP)], [C['grey'], C['gold'], C['teal2']], fmt='0', vmin=80, vmax=100, major=5, lsize=8, gap=35, overlap=-5, font=9)
rows = [[BF('Benchmark'), BF(''), BF('90 or more'), BF('90 or more'), BF('90 or more')]]
for s, r in zip(MPS, MP):
    a = mr[r][5]; rows.append([s, f"{a['n_uc']} ({a['pass']} / {a['int']} / {a['fail']})", (f"{a['mp']:.1f}", tone(a['mp'], 90, 80)), (f"{a['ds']:.1f}", tone(a['ds'], 90, 80)), (f"{a['fv']:.1f}", tone(a['fv'], 90, 80))])
table(sl, 0.5, 4.5, 8.0, ['Division', 'UCs assessed (pass / int / fail)', 'Micro plan score', 'Desk review score', 'Field validation score'], rows, [1.3, 2.2, 1.5, 1.5, 1.6], row_h=0.34, head_h=0.5, size=10.5, head_size=9.5, zebra=False)
low = d['mpqR'] and d['mpqLowR'][d['CAMP']]
lowtxt = ', '.join(f"{x['u'].title()} ({x['d'].title()}, {x['mp']:.1f})" for x in sorted(low, key=lambda x: x['mp'])) if low else 'none'
callout(sl, 8.7, 4.8, 4.15, 1.8, [[(f'{CS}: {mr[d["CAMP"]][5]["pass"]} of {mr[d["CAMP"]][5]["n_uc"]} UCs assessed so far passed. Below 90: {lowtxt}.', {'size': 11})]], 'UCs to improve', 'gold', size=11)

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
text(sl, 1.2, 3.55, 10.5, 1.0, ['Union councils below 95% coverage, by campaign', 'Poorly covered and missed areas found by ICM'], 18, False, 'A9D8CF', spacing=4)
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

os.makedirs(os.path.join(HERE, 'out'), exist_ok=True)
out = os.path.join(HERE, 'out', 'Divisional_Task_Force_Meeting.pptx'); dk.save(out)
open(os.path.join(ROOT, 'decks', 'ALL_dtf.pptx.txt'), 'w').write(base64.b64encode(open(out, 'rb').read()).decode())
print('saved', out, dk.n, 'slides')

