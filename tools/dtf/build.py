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
         ('Polio cases in Kohat Division', 'Case table and spot map, 2019 to 2026'),
         (f'Operational profile, {CAMP}', 'Target children, AICs and teams from the NEAP'),
         ('Last two campaigns', f'Coverage, ICM and post-campaign review: {S1} and {S2}'),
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

# ------------------------------------------------------------------ 8 coverage 1
c1 = d['cov'][L1]; c2 = d['cov'][L2]
sl = dk.slide(); header(dk, sl, f'Last two campaigns: coverage, {S1} and {S2}', 'Children covered as a share of the target, by district', 4, source='Source: control room data entered by UC. Benchmark: coverage 95% or more in every UC.')
card(sl, 0.5, 1.28, 7.6, 4.95); card_title(sl, 0.5, 1.28, 7.6, 'Coverage by district', 'Children covered ÷ target children')
bar_chart(sl, 0.6, 1.75, 7.4, 4.4, NN, [(S1, [x['cov'] for x in c1]), (S2, [x['cov'] for x in c2])], [C['grey'], C['teal2']], fmt='0.0%', vmin=0.9, vmax=1.0, major=0.02, lsize=10, gap=50, overlap=-5, font=11)
a1, a2 = c1[-1], c2[-1]
rows = [['Target children', nf(a1['tg']), nf(a2['tg'])], ['Children covered', nf(a1['cv']), nf(a2['cv'])], ['Coverage', (pc(a1['cov']), tone(a1['cov'], .95, .9)), (pc(a2['cov']), tone(a2['cov'], .95, .9))], ['UCs below 95%', (f"{a1['low95']} of {a1['n']}", tone(a1['low95'], 0, hi=False)), (f"{a2['low95']} of {a2['n']}", tone(a2['low95'], 0, hi=False))], ['Missed children recorded', nf(a1['rm']), nf(a2['rm'])], ['Covered the same day', (pc(a1['sd'], 0), tone(a1['sd'], .4, .3)), (pc(a2['sd'], 0), tone(a2['sd'], .4, .3))]]
table(sl, 8.3, 1.28, 4.55, ['Division', S1, S2], rows, [2.1, 1.2, 1.2], row_h=0.46, head_h=0.42, size=11.5)
bad = [N[i] for i in range(5) if c2[i]['low95'] > 0]
worst = max(range(5), key=lambda i: c2[i]['low95'])
callout(sl, 8.3, 4.62, 4.55, 1.61, [[(f'Division coverage moved from {pc(a1["cov"])} to {pc(a2["cov"])}. UCs below 95% went from {a1["low95"]} to {a2["low95"]}; {N[worst]} has {c2[worst]["low95"]} of them.', {'size': 12})]], 'Key message', 'teal' if a2['cov'] >= .95 else 'fail')

# ------------------------------------------------------------------ 9 coverage 2
sl = dk.slide(); header(dk, sl, f'Last two campaigns: missed children and low coverage UCs', f'{S1} and {S2}', 4, source='Same-day coverage = recorded missed children covered on the same day. Benchmark 40% or more. Source: control room data.')
card(sl, 0.5, 1.28, 6.0, 4.95); card_title(sl, 0.5, 1.28, 6.0, 'Missed children covered the same day', 'Share of recorded missed children covered on the day')
bar_chart(sl, 0.6, 1.9, 5.8, 4.25, NN, [(S1, [x['sd'] for x in c1]), (S2, [x['sd'] for x in c2])], [C['grey'], C['teal2']], fmt='0%', vmin=0, vmax=0.8, major=0.2, lsize=10, gap=50, overlap=-5)
card(sl, 6.7, 1.28, 6.15, 4.95); card_title(sl, 6.7, 1.28, 6.15, f'Lowest coverage UCs, {S2}', 'UCs below the 95% benchmark, lowest first')
lu = d['lowUC'][L2][:9]
rows = [[u['u'].title(), N[D.index(u['d'])], nf(u['tg']), (pc(u['cov'], 0), tone(u['cov'], .95, .9))] for u in lu]
table(sl, 6.85, 1.95, 5.85, ['Union council', 'District', 'Target', 'Coverage'], rows, [2.3, 1.3, 1.0, 1.1], row_h=0.39, head_h=0.36, size=11, align=['l', 'l', 'c', 'c'])
sdbad = [N[i] for i in range(5) if c2[i]['sd'] is not None and c2[i]['sd'] < .4]
msg = f'Same-day coverage of missed children was {pc(a2["sd"],0)} in {S2} against a 40% benchmark' + (f' (below benchmark: {", ".join(sdbad)}). ' if sdbad else ', met by every district. ') + f'{a2["low95"]} UCs remain below 95% coverage.'
callout(sl, 0.5, 6.3 - 0.02, 12.35, 0.45, [[(msg, {'size': 12})]], 'Key message')

# ------------------------------------------------------------------ 10 ICM
i1 = d['icm'][L1]; i2 = d['icm'][L2]
sl = dk.slide(); header(dk, sl, f'Last two campaigns: ICM, {S1} and {S2}', 'Independent campaign monitoring: recall of vaccination and finger-mark checks, by district', 4, source='ICM recall = children vaccinated (by recall) ÷ children seen. FM seen = finger-marked children ÷ children checked. Benchmarks 90% and 95%.')
card(sl, 0.5, 1.28, 6.1, 3.45); card_title(sl, 0.5, 1.28, 6.1, 'ICM recall', 'Benchmark 90%')
bar_chart(sl, 0.6, 1.85, 5.9, 2.85, NN, [(S1, [x['rec'] for x in i1]), (S2, [x['rec'] for x in i2])], [C['grey'], C['teal2']], fmt='0%', vmin=0.7, vmax=1.0, major=0.1, lsize=9.5, gap=45, overlap=-5, font=10)
card(sl, 6.75, 1.28, 6.1, 3.45); card_title(sl, 6.75, 1.28, 6.1, 'Finger mark seen (FM seen)', 'Benchmark 95%')
bar_chart(sl, 6.85, 1.85, 5.9, 2.85, NN, [(S1, [x['fmp'] for x in i1]), (S2, [x['fmp'] for x in i2])], [C['grey'], C['teal2']], fmt='0%', vmin=0.7, vmax=1.0, major=0.1, lsize=9.5, gap=45, overlap=-5, font=10)
j1, j2 = i1[-1], i2[-1]
rows = [[nm, nf(a['cl']), nf(a['seen']), (pc(a['rec']), tone(a['rec'], .9, .85)), (pc(a['fmp']), tone(a['fmp'], .95, .9)), nf(a['nt'])] for nm, a in zip(NN, i2)]
table(sl, 0.5, 4.88, 8.3, ['District', 'Clusters', 'Children seen', f'Recall {S2}', f'FM seen {S2}', 'Never-treated'], rows, [1.3, 1, 1.3, 1.2, 1.2, 1.1], row_h=0.235, head_h=0.3, size=10, head_size=10, bold_last=True)
lowr = [NN[i] for i in range(5) if i2[i]['rec'] is not None and i2[i]['rec'] < .9]
callout(sl, 9.0, 4.88, 3.85, 1.7, [[(f'Division recall {pc(j1["rec"])} in {S1} and {pc(j2["rec"])} in {S2}; FM seen {pc(j2["fmp"])}.' + (f' Recall below 90%: {", ".join(lowr)}.' if lowr else ' Recall is above 90% everywhere.'), {'size': 12})]], 'Key message')

# ------------------------------------------------------------------ 11 post campaign
m1 = d['ms'][L1]; m2 = d['ms'][L2]
sl = dk.slide(); header(dk, sl, f'Last two campaigns: post-campaign review, {S1} and {S2}', 'Lot quality assurance sampling (LQAS) and market survey', 4, source='LQAS: one lot per sampled UC (pass, intermediate, fail). The LQAS files have no Orakzai lots in SNID Sep. Market survey: children checked for a finger mark at markets, health facilities and other sites.')
card(sl, 0.5, 1.28, 6.1, 3.0); card_title(sl, 0.5, 1.28, 6.1, f'LQAS result by district, {S2}', 'Number of UCs sampled')
lq = d['cov'][L2][:5]
bar_chart(sl, 0.6, 1.85, 5.9, 2.4, N, [('Pass', [x['lqP'] for x in lq]), ('Intermediate', [x['lqI'] for x in lq]), ('Fail', [x['lqF'] for x in lq])], [C['pass_'], C['watch'], C['fail']], stacked=True, fmt='0;;', lsize=11, gap=45, font=10)
card(sl, 6.75, 1.28, 6.1, 3.0); card_title(sl, 6.75, 1.28, 6.1, 'Market survey: children with a finger mark', 'Marked ÷ checked')
bar_chart(sl, 6.85, 1.85, 5.9, 2.4, NN, [(S1, [x['mk'] / x['chk'] if x['chk'] else 0 for x in m1]), (S2, [x['mk'] / x['chk'] if x['chk'] else 0 for x in m2])], [C['grey'], C['teal2']], fmt='0%', vmin=0.8, vmax=1.0, major=0.05, lsize=9.5, gap=45, overlap=-5, font=10)
la, lb = d['cov'][L1][-1], d['cov'][L2][-1]
rows = [['Lots sampled', nf(la['lqn']), nf(lb['lqn'])], ['Passed', nf(la['lqP']), nf(lb['lqP'])], ['Intermediate', nf(la['lqI']), nf(lb['lqI'])], ['Failed', (nf(la['lqF']), tone(la['lqF'], 0, hi=False)), (nf(lb['lqF']), tone(lb['lqF'], 0, hi=False))], ['Market survey marked', pc(m1[-1]['mk'] / m1[-1]['chk']), pc(m2[-1]['mk'] / m2[-1]['chk'])]]
table(sl, 0.5, 4.42, 5.2, ['Division', S1, S2], rows, [2.2, 1.0, 1.0], row_h=0.34, head_h=0.34, size=11)
fl = d['lqFail'][L2]; fl2 = d['lqFail'][L1]
ftxt = '; '.join(f"{x['u'].title()} ({N[D.index(x['d'])]}, {x['lq'].lower()})" for x in fl) if fl else 'none'
callout(sl, 5.9, 4.42, 6.95, 2.05, [[(f'{S2}: {lb["lqP"]} of {lb["lqn"]} lots passed. Not passed: {ftxt}.', {'size': 12})], [(f'{S1}: {la["lqP"]} of {la["lqn"]} passed; not passed: ' + '; '.join(f"{x['u'].title()} ({x['lq'].lower()})" for x in fl2) + '.', {'size': 12})], [(f'Market survey: {pc(m2[-1]["mk"]/m2[-1]["chk"])} of {nf(m2[-1]["chk"])} children checked were marked in {S2}.', {'size': 12})]], 'Key message')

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

# ------------------------------------------------------------------ 14 ES table
sl = dk.slide(); header(dk, sl, 'Environmental surveillance: results by site and year', 'Samples, enterovirus isolation, Sabin-like and wild poliovirus results', 6, source='* 2026 is year to date. NPEV = non-polio enterovirus (a sign the sewage test is sensitive; benchmark 50% or more). SL = Sabin-like poliovirus; NVI = no virus isolated. Source: National ES results file.')
rows = []
for r in es:
    w = int(r[8]) > 0
    rows.append([r[0], r[1], r[2], r[3], (r[4], tone(pnum(r[4]), 50) if True else {}), r[6], (r[8], {'fill': C['fail_s'], 'color': 'fail', 'bold': True} if w else {}), r[9], r[10]])
table(sl, 0.5, 1.28, 12.35, ['Site', 'District', 'Year', 'Samples', 'NPEV %', 'Sabin-like %', 'WPV1', 'cVDPV', 'Last sample'], rows, [3.2, 1.1, 0.8, 0.9, 1.0, 1.1, 0.8, 0.8, 1.8], row_h=0.36, head_h=0.4, size=11, align=['l', 'l', 'c', 'c', 'c', 'c', 'c', 'c', 'l'], first_bold=True)
callout(sl, 0.5, 6.1, 12.35, 0.5, [[('Red rows mark WPV1-positive years. Samples after 9 September 2026 are not yet in the national file.', {'size': 12})]], 'Note', 'gold', size=12)

# ------------------------------------------------------------------ 15 ES monthly grid
mt = d['sv']['sv-es'][2]['t']
sl = dk.slide(); header(dk, sl, 'Environmental surveillance: monthly results, 2024 to 2026', 'Result of each monthly sample at each site', 6, source='Source: National ES results file. WPV1 and cVDPV in red; Sabin-like (SL) and NPEV in green and teal; blank cells are months not yet reported.')
def cellfor(v):
    if not v: return ('', {'fill': 'FFFFFF'})
    if 'WPV1' in v or 'VDPV' in v: return (v, {'fill': C['fail'], 'color': 'white', 'bold': True, 'size': 8.5})
    if v.startswith('Not'): return ('n/c', {'fill': 'E7ECEB', 'color': 'muted', 'size': 8.5})
    if v == 'NVI': return ('NVI', {'fill': 'E7ECEB', 'color': 'muted', 'size': 8.5})
    if 'SL' in v and 'NPEV' in v: return (v, {'fill': '9AD6B8', 'color': 'ink', 'size': 8.5})
    if 'NPEV' in v: return (v, {'fill': 'BFE5DC', 'color': 'ink', 'size': 8.5})
    return (v, {'fill': C['pass_s'], 'color': 'ink', 'size': 8.5})
rows = []
for r in mt[1:]:
    rows.append([(r[0].replace(' - ', '\n'), {'size': 9, 'bold': True})] + [cellfor(v) for v in r[1:]])
table(sl, 0.5, 1.28, 12.35, ['Site and year'] + [m for m in ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']], rows, [2.6] + [0.8] * 12, row_h=0.41, head_h=0.34, size=8.5, head_size=10, zebra=False)

# ------------------------------------------------------------------ 16 readiness
rd = d['rdy']; K = d['rdyKeys']
RIND = [('dpec', 'DPEC held in time', 'Coordination', 1), ('dc', 'DC attended', 'Coordination', 1), ('dho', 'DHO attended', 'Coordination', 1), ('must', 'Must members attended', 'Coordination', 1), ('ucmo', 'UCMO present', 'UC level', 1), ('ucsec', 'UC secretary present', 'UC level', 1), ('aic', 'AICs trained', 'Preparedness', 1), ('team', 'Teams trained', 'Preparedness', 1), ('fv', 'Micro plan field validated', 'Preparedness', 1), ('adult', 'Team members all above 18 years', 'Team composition', 1), ('local', 'Teams with local members', 'Team composition', .8), ('govt', 'Teams with a government accountable member', 'Team composition', .8), ('female', 'Teams with female members', 'Team composition', .8)]
sl = dk.slide(); header(dk, sl, f'{CAMP} pre-campaign status: NEAP readiness', 'Share of UCs meeting each readiness requirement, by district', 7, source=f'Source: NEAP readiness, {CAMP}. Each figure is the average over UCs. Green meets the benchmark (100%; 80% for local, government accountable and female teams), red does not.')
rows = []; prev = None
for k, lab, grp, b in RIND:
    i = K.index(k); r = [(lab, {'bold': False, 'size': 10.5})]
    for j in range(6):
        v = rd[j]['v'][i]; r.append((pc(v, 0) if v is not None else '–', tone(v, b - 1e-9) if v is not None else {}))
    rows.append([(grp, {'color': 'teal', 'bold': True, 'size': 9.5, 'fill': C['mint']})] + r)
table(sl, 0.5, 1.28, 8.6, ['Group', 'Requirement'] + NN, rows, [1.35, 3.2] + [0.8] * 6, row_h=0.375, head_h=0.4, size=10.5, head_size=10, zebra=False, align=['l', 'l'] + ['c'] * 6, first_bold=True)
v = lambda k: rd[5]['v'][K.index(k)]
tt_low = sorted(range(5), key=lambda i: rd[i]['v'][K.index('team')])[:3]
g_ok = [N[i] for i in range(5) if rd[i]['v'][K.index('govt')] >= .8]; f_low = [N[i] for i in range(5) if rd[i]['v'][K.index('female')] < .8]
rows_side = [
    f"Teams trained: {pc(v('team'),0)} division-wide (lowest: " + ', '.join(f"{N[i]} {pc(rd[i]['v'][K.index('team')],0)}" for i in tt_low) + ').',
    f"Teams with a government accountable member: {pc(v('govt'),0)} against an 80% benchmark; " + (('met only by ' + ', '.join(g_ok) + '.') if g_ok else 'met by no district.'),
    f"Teams with a female member: {pc(v('female'),0)}; below 80% in {', '.join(f_low) if f_low else 'no district'}.",
    f"AICs trained {pc(v('aic'),0)} and micro plans field validated {pc(v('fv'),1)}."]
callout(sl, 9.3, 1.28, 3.55, 5.0, [[(t, {'size': 12})] for t in rows_side], 'What needs attention', 'fail', size=12)

# ------------------------------------------------------------------ 17 training status
aic = d['aict']; ta = aic[-1]; ttd = {x['nm']: x for x in d['tt']}; tdv = ttd['DIVISION']; mq = d['mpq']; mdv = mq[-1]; ne = d['neap']
mp_pass = sum(x['MPDR_Passed'] for x in ne); mp_int = sum(x['MPDR_Int'] for x in ne); mp_f = sum(x['MPDR_Failed'] for x in ne); mp_tot = mp_pass + mp_int + mp_f
sl = dk.slide(); header(dk, sl, f'{CAMP} pre-campaign status: trainings, micro plans and composition', 'Monitored training sessions, MPQA and composition of AICs and teams', 7, source=f'Source: AIC/UCMO and team training monitoring, MPQA, NEAP, {CAMP}. Attendance benchmark 90%. Training figures cover sessions monitored so far.')
cols = [('AIC and UCMO training', [(nf(ta['sess']), 'sessions monitored'), (pc(ta['a'] / ta['e'], 0), 'attended of expected', 'fail' if ta['a'] / ta['e'] < .9 else 'pass'), (pc(ta['f'] / ta['a'], 0), 'female participants')]),
        ('Team training', [(nf(tdv['s']), 'sessions monitored'), (pc(tdv['pa'] / tdv['exp'], 0), 'attended of expected', 'fail' if tdv['pa'] / tdv['exp'] < .9 else 'pass'), (pc(tdv['fe'] / tdv['pa'], 0), 'female participants')]),
        ('Micro plan quality (MPQA)', [(nf(mdv['n_uc']), 'UCs assessed'), (f"{mdv['pass']} / {mdv['int']} / {mdv['fail']}", 'pass / intermediate / fail', 'pass' if mdv['fail'] == 0 and mdv['int'] == 0 else 'watch'), (f"{mdv['mp']:.0f}", 'average micro plan score')]),
        ('Micro plan desk review (NEAP)', [(nf(mp_tot), 'micro plans reviewed'), (nf(mp_pass), 'passed', 'pass'), (nf(mp_int + mp_f), 'intermediate or failed', 'watch' if mp_int + mp_f else 'pass')])]
for i, (t, ks) in enumerate(cols):
    x = 0.5 + i * 3.1; card(sl, x, 1.28, 2.97, 2.05); text(sl, x + 0.15, 1.34, 2.7, 0.3, t, 12.5, True, 'teal')
    for j, k in enumerate(ks):
        tn = k[2] if len(k) > 2 else None; col = {'fail': 'fail', 'pass': 'pass_', 'watch': 'watch', None: 'teal'}[tn]
        text(sl, x + 0.15, 1.7 + j * 0.54, 1.25, 0.5, k[0], 19 if len(k[0]) < 8 else 14, True, col, anchor='m'); text(sl, x + 1.45, 1.7 + j * 0.54, 1.45, 0.5, k[1], 10.5, False, 'muted', anchor='m')
card(sl, 0.5, 3.48, 6.1, 3.05); card_title(sl, 0.5, 3.48, 6.1, 'Attendance at training, % of expected', 'AIC and UCMO training and team training')
at_a = [x['a'] / x['e'] if x['e'] else 0 for x in aic]; tt_l = [ttd[k] for k in D] + [tdv]; at_t = [x['pa'] / x['exp'] if x.get('exp') else 0 for x in tt_l]
bar_chart(sl, 0.6, 4.1, 5.9, 2.4, NN, [('AIC and UCMO training', at_a), ('Team training', at_t)], [C['teal2'], C['gold']], fmt='0%', vmin=0.5, vmax=1.0, major=0.1, lsize=9, gap=45, overlap=-5, font=10)
card(sl, 6.75, 3.48, 6.1, 3.05); card_title(sl, 6.75, 3.48, 6.1, 'Government accountable and female members', 'Share of AICs and of mobile teams (NEAP)')
ac = d['aicc']
bar_chart(sl, 6.85, 4.1, 5.9, 2.4, NN, [('Govt accountable AICs', [x['g'] / x['aic'] for x in ac]), ('Govt accountable teams', [r['v'][K.index('govt')] for r in rd]), ('Female AICs', [x['f'] / x['aic'] for x in ac]), ('Female teams', [r['v'][K.index('female')] for r in rd])], [C['teal2'], '7FC8BD', C['gold'], 'F0D08A'], fmt='0%', vmin=0, vmax=1.0, major=0.25, lsize=8, gap=35, overlap=-5, font=9.5)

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

os.makedirs(os.path.join(HERE, 'out'), exist_ok=True)
out = os.path.join(HERE, 'out', 'Divisional_Task_Force_Meeting.pptx'); dk.save(out)
open(os.path.join(ROOT, 'decks', 'ALL_dtf.pptx.txt'), 'w').write(base64.b64encode(open(out, 'rb').read()).decode())
print('saved', out, dk.n, 'slides')
