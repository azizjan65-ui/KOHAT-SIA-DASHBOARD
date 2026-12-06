"""District Readiness Meeting decks (NID Dec, chaired by the Deputy Commissioner), one per district.
Same pattern as the Divisional Task Force deck (build.py) but every table is tehsil / UC level for one district.
Usage (repo root):  python3 tools/dtf/build_district.py [HANGU KARAK ...]
Writes tools/dtf/out/District_Readiness_<DISTRICT>.pptx and decks/<DISTRICT>_dtf.pptx.txt
"""
import json, os, sys, re, base64, datetime
sys.path.insert(0, os.path.dirname(__file__))
from lib import *
import pcr3

HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.abspath(os.path.join(HERE, '..', '..'))
d = json.load(open(os.path.join(HERE, 'dtf_data.json')))
_src = open(os.path.join(ROOT, 'index.html')).read()
DATA = json.JSONDecoder().raw_decode(_src[_src.find('{', _src.find('const DATA')):])[0]
PD = json.loads(re.search(r'const PROFD=(\{.*?\});\s*window\.opXls', _src, re.S).group(1))
TODAY = os.environ.get('DTF_DATE') or datetime.date.today().strftime('%-d %B %Y')
DS = d['D']; CAMP = d['CAMP']; CS = CAMP.replace(' 2026', ''); L1, L2 = d['LAST2']; S1, S2 = L1.replace(' 2026', ''), L2.replace(' 2026', '')
PREV = d['prevCamp']
pc = lambda v, p=0: '–' if v is None else f'{v*100:.{p}f}%'
nf = lambda v: '–' if v is None else f'{int(round(v)):,}'
BF = lambda t: (t, {'fill': C['mint'], 'color': 'teal', 'bold': True})
TOT = {'fill': 'E4EEEC', 'bold': True}
K = d['rdyKeys']
RIND = [('dpec', 'DPEC held in time', 'Coordination', 1), ('dc', 'DC attended', 'Coordination', 1), ('dho', 'DHO attended', 'Coordination', 1), ('must', 'Must members attended', 'Coordination', 1), ('ucmo', 'UCMO present', 'UC level', 1), ('ucsec', 'UC secretary present', 'UC level', 1), ('aic', 'AICs trained', 'Preparedness', 1), ('team', 'Teams trained', 'Preparedness', 1), ('fv', 'Micro plan field validated', 'Preparedness', 1), ('adult', 'Team members all above 18 years', 'Team composition', 1), ('local', 'Teams with local members', 'Team composition', .8), ('govt', 'Teams with a government accountable member', 'Team composition', .8), ('female', 'Teams with female members', 'Team composition', .8)]
G = d['surv']; wpv = {r[0]: r[1:] for r in G['wpv']}


def tn(x): return (x or '').upper().strip()
def tt_(x): return (x or '').title().replace('B.D.Shah', 'B.D.Shah')
def rows_of(key, r, dist, field='d'): return [x for x in DATA[key] if x.get('r', x.get('Round')) == r and x.get(field) == dist]


def build(DIST):
    di = DS.index(DIST); NAME = DIST.title(); dk = Deck(f'District Readiness Meeting  ·  {NAME}  ·  Polio Eradication Programme')
    # tehsil list (from the NEAP profile of the campaign), in order of size
    prof = rows_of('prof', CAMP, DIST); profp = rows_of('prof', PREV, DIST)
    TEH = sorted({tn(x['t']) for x in prof}); NT = len(TEH)
    TL = lambda t: next((x['t'] for x in prof if tn(x['t']) == t), t).title().replace('B.D.Shah', 'B.D.Shah')
    TN = [TL(t) for t in TEH]; COLS = TEH + ['DIST']; CN = TN + [NAME + ' total']
    def sel(rows, t): return rows if t == 'DIST' else [x for x in rows if tn(x['t']) == t]
    ucs = {r: rows_of('uc', r, DIST) for r in (L1, L2)}
    chair = 'Deputy Commissioner'
    # ================================================================ title
    sl = dk.slide(); rect(sl, 0, 0, W, H, C['teal'])
    for (cx, cy, r, col) in [(11.2, 1.3, 3.4, '0F4A47'), (12.6, 6.3, 2.6, '0F4A47'), (9.4, 5.6, 1.5, '135853')]:
        rect(sl, cx - r / 2, cy - r / 2, r, r, col, shape=MSO_SHAPE.OVAL)
    rect(sl, 0.9, 2.05, 0.1, 2.55, C['gold'])
    text(sl, 1.2, 1.55, 10, 0.4, f'POLIO ERADICATION PROGRAMME  ·  DISTRICT {DIST}', 14, True, 'A9D8CF')
    text(sl, 1.2, 2.0, 10.8, 1.8, ['District Readiness', f'Meeting: {CS}'], 50, True, 'white', spacing=0)
    text(sl, 1.2, 4.0, 10, 0.5, f'Deputy Commissioner Office, {NAME}', 22, False, 'gold')
    text(sl, 1.2, 4.75, 10.5, 0.4, '  ·  '.join(TN), 16, False, 'white')
    text(sl, 1.2, 5.25, 10.5, 0.4, f'Briefing prepared {TODAY}  ·  {CS} begins 12 December 2026', 13, False, 'A9D8CF', italic=True)
    rect(sl, 0, H - 0.22, W, 0.22, C['gold']); dk.n = 1
    # ================================================================ agenda
    sl = dk.slide(); header(dk, sl, 'Agenda', f'Seven items for the {NAME} District Readiness Meeting')
    items = [('Polio situation', 'Wild poliovirus worldwide and in Pakistan'), (f'Polio cases in {NAME}', 'Case table and spot map'), (f'Operational profile, {CAMP}', 'Target children, AICs, teams and workforce by tehsil'),
             ('Last two campaigns', f'Coverage, missed children, ICM, LQAS and market survey: {S1} and {S2}'), ('Surveillance', f'AFP indicators and environmental surveillance in {NAME}'),
             (f'{CAMP}: pre-campaign status', 'Readiness, trainings and micro plans by tehsil and UC'), ('Gaps and support requested', f'Actions for the {chair} and the district team before 12 December')]
    for i, (t, s) in enumerate(items):
        col = i // 4; row = i % 4; x = 0.6 + col * 6.2; y = 1.5 + row * 1.35
        card(sl, x, y, 5.95, 1.15)
        b = rect(sl, x + 0.18, y + 0.2, 0.75, 0.75, C['teal2'], shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.18); shape_text(b, str(i + 1), 28, True, 'white')
        text(sl, x + 1.15, y + 0.17, 4.7, 0.45, t, 19, True, 'teal'); text(sl, x + 1.15, y + 0.62, 4.7, 0.45, s, 12, False, 'muted')
    card(sl, 6.8, 5.6, 5.95, 1.15, 'teal', 'teal')
    text(sl, 7.05, 5.68, 5.5, 1.0, [[('Where we are', {'size': 11, 'bold': True, 'color': 'gold'})], [(f'{CS} starts on 12 December. This briefing closes with the gaps to fix in {NAME} before then.', {'size': 14, 'color': 'white'})]], anchor='m')

    # ================================================================ 1 polio situation
    sl = dk.slide(); header(dk, sl, 'Polio situation: wild poliovirus (WPV1)', 'Cases in 2026 to date compared with 2025', 1, source='Source: GPEI Polio This Week (2 Dec 2026), WHO EMRO (Afghanistan, to 1 Nov 2026), NEOC and RRL Islamabad. Figures change every week.')
    for i, c in enumerate(['Pakistan', 'Afghanistan', 'Global']):
        a = wpv[c]; kpi(sl, 0.5 + i * 2.22, 1.28, 2.1, 1.5, str(a[0]), c, f'2026 WPV1 cases  ·  {a[1]} same point 2025, {a[2]} in all 2025', tone='fail' if c == 'Pakistan' else None)
    card(sl, 0.5, 2.95, 6.55, 2.9); card_title(sl, 0.5, 2.95, 6.55, 'WPV1 cases by country', '2026 to date, same period 2025, and all of 2025')
    cs3 = ['Pakistan', 'Afghanistan', 'Global']
    bar_chart(sl, 0.6, 3.55, 6.35, 2.27, cs3, [('2026 to date', [wpv[c][0] for c in cs3]), ('2025 same period', [wpv[c][1] for c in cs3]), ('All of 2025', [wpv[c][2] for c in cs3])], [C['fail'], C['grey'], 'C9D3D1'], fmt='0', gap=60, overlap=-5)
    card(sl, 7.25, 1.28, 5.6, 4.57); card_title(sl, 7.25, 1.28, 5.6, 'WPV1 cases in Pakistan by province, 2026')
    rws = []
    for r in G['pk']:
        t_ = r[0].startswith('Pakistan'); hot = r[1] > 0 and not t_
        rws.append([(r[0], {}), (str(r[1]), {'fill': C['fail_s'] if hot else None, 'color': 'fail' if hot else 'ink', 'bold': True}), (r[2] or '–', {'align': 'l', 'size': 10})])
    table(sl, 7.4, 1.85, 5.3, ['Province', 'Cases', 'Districts'], rws, [1.7, 0.7, 2.9], row_h=0.5, align=['l', 'c', 'l'], bold_last=True)
    pk = wpv['Pakistan']
    callout(sl, 0.5, 5.98, 12.35, 0.62, [[(f'Pakistan has {pk[0]} WPV1 cases in 2026 against {pk[1]} at the same point in 2025. Ten of the twelve cases are in Khyber Pakhtunkhwa, so every district of Kohat Division must keep its guard up.', {'size': 12.5})]], 'Key message')

    # ================================================================ 2 cases in district
    cf = [c for c in d['confirmed'] if c['d'] == di]; wp = [c for c in cf if c['cls'] == 'WPV1']; cp = [c for c in cf if c['cls'] != 'WPV1']
    sl = dk.slide(); header(dk, sl, f'Polio cases in {NAME}', 'Confirmed (WPV1) and polio-compatible cases, 2019 to 2026', 2, source='Source: EOC confirmed and compatible case list and UC boundaries. RI = routine immunization OPV doses; SIA = doses received in campaigns. Red = confirmed WPV1, orange = polio-compatible.')
    cm = json.load(open(os.path.join(HERE, 'maps', 'case_maps.json'))); ratio = cm[DIST]
    mh = 4.1; mw = mh * ratio
    if mw > 6.0: mw = 6.0; mh = mw / ratio
    sl.shapes.add_picture(os.path.join(HERE, 'maps', f'case_{DIST}.jpg'), Inches(0.5), Inches(1.3), Inches(mw), Inches(mh))
    kpi(sl, 0.5, 1.3 + mh + 0.15, 1.9, 1.1, str(len(wp)), 'WPV1 cases', '2019 to 2026', tone='fail' if wp else 'pass'); kpi(sl, 2.5, 1.3 + mh + 0.15, 1.9, 1.1, str(len(cp)), 'Compatible cases', '2020 and 2021', tone='watch' if cp else 'pass')
    x0 = 0.5 + max(mw, 4.4) + 0.3
    if cf:
        rws = []
        for c in sorted(cf, key=lambda c: (-c['year'], -c['n'])):
            w_ = c['cls'] == 'WPV1'
            rws.append([(c['cls'], {'fill': C['fail_s'] if w_ else C['watch_s'], 'color': 'fail' if w_ else 'watch', 'bold': True}), str(c['year']), c['teh'].title(), c['ucn'].title(), c['epid'], c['onset'].replace('-', '/'), f"{c['age']} m", c['sex'], str(c['ri']), str(c['sia'])])
        table(sl, x0, 1.3, W - x0 - 0.48, ['Class', 'Year', 'Tehsil', 'Union council', 'EPID number', 'Onset', 'Age', 'Sex', 'RI', 'SIA'], rws[:14], [1.1, 0.5, 1.15, 1.2, 1.2, 0.95, 0.55, 0.35, 0.85, 0.55], row_h=0.32, head_h=0.38, size=10, head_size=9.5, align=['c', 'c', 'l', 'l', 'c', 'c', 'c', 'c', 'c', 'c'], first_bold=False)
        last = sorted(cf, key=lambda c: datetime.datetime.strptime(c['onset'], '%d-%m-%Y'), reverse=True)[0]
        callout(sl, x0, 6.0 - (0.0), W - x0 - 0.48, 0.62, [[(f"Most recent: {last['cls']}, {last['ucn'].title()} UC, {last['teh'].title()}, onset {datetime.datetime.strptime(last['onset'], '%d-%m-%Y').strftime('%-d %b %Y')}.", {'size': 11.5})]], 'Most recent case', 'fail' if last['cls'] == 'WPV1' else 'gold', size=11.5)
    else:
        callout(sl, x0, 1.3, W - x0 - 0.48, 1.3, [[(f'No confirmed or polio-compatible case has been reported from {NAME} since 2019. Surveillance and campaign quality must keep it that way.', {'size': 13})]], 'No polio case', 'pass')

    # ================================================================ 3 operational profile
    def pagg(rows, t):
        z = sel(rows, t); return {'n': len(z), 'hh': sum(x['hh'] for x in z), 'aic': sum(x['aic'] for x in z), 'mob': sum(x['mob'] for x in z), 'fix': sum(x['fix'] for x in z), 'tr': sum(x['tr'] for x in z)}
    P = {t: pagg(prof, t) for t in COLS}; PP = {t: pagg(profp, t) for t in COLS}; pt = P['DIST']; pp = PP['DIST']
    sl = dk.slide(); header(dk, sl, f'Operational profile: {CAMP}', f'Target children, area in-charges and teams in {NAME}, by tehsil', 3, source=f'Source: NEAP, {CAMP}. Change is against {PREV}. Children are under 5 years.')
    ks = [(nf(pt['hh']), 'Target children', 'under 5 years'), (nf(pt['n']), 'Union councils', f'{NT} tehsil' + ('s' if NT > 1 else '')), (nf(pt['aic']), 'Area in-charges', 'AICs'), (nf(pt['mob']), 'Mobile teams', ''), (nf(pt['fix']), 'Fixed teams', ''), (nf(pt['tr']), 'Transit teams', '')]
    for i, (v, l, s) in enumerate(ks): kpi(sl, 0.5 + i * 2.08, 1.28, 1.95, 1.3, v, l, s)
    rws = []
    for t, cn in zip(COLS, CN):
        p = P[t]; q = PP[t]; r_ = [cn, nf(p['n']), nf(p['hh']), f"{p['hh'] - q['hh']:+,}", nf(p['aic']), nf(p['mob']), nf(p['fix']), nf(p['tr']), f"{p['hh'] / p['mob']:.0f}" if p['mob'] else '–']
        rws.append([(x, TOT) for x in r_] if t == 'DIST' else r_)
    table(sl, 0.5, 2.75, 8.1, ['Tehsil', 'UCs', 'Target children', f'Change vs {PREV.replace(" 2026", "")}', 'AICs', 'Mobile teams', 'Fixed teams', 'Transit teams', 'Children per mobile team'], rws, [1.5, 0.55, 1.05, 1.0, 0.6, 0.8, 0.75, 0.8, 1.05], row_h=0.4, head_h=0.65, size=11.5, head_size=9.5, zebra=False)
    card(sl, 8.8, 2.75, 4.05, 3.0); card_title(sl, 8.8, 2.75, 4.05, 'Mobile teams by tehsil')
    bar_chart(sl, 8.85, 3.2, 3.95, 2.5, TN, [('Mobile teams', [P[t]['mob'] for t in TEH])], [C['teal2']], kind='bar', fmt='#,##0', legend=False, lsize=11, gap=40, font=11, vmin=0)
    callout(sl, 0.5, 5.9, 12.35, 0.7, [[(f'{nf(pt["mob"])} mobile teams reach {nf(pt["hh"])} children in {NAME}, about {pt["hh"] / pt["mob"]:.0f} children per team. Against {PREV.replace(" 2026", "")}: target {pt["hh"] - pp["hh"]:+,}, AICs {pt["aic"] - pp["aic"]:+}, mobile teams {pt["mob"] - pp["mob"]:+}, transit teams {pt["tr"] - pp["tr"]:+}.', {'size': 12.5})]], 'Key message')

    # ================================================================ 3b workforce
    cols = PD['cols']; ci = [i for i, c in enumerate(cols) if c.startswith(NAME) or (DIST == 'KURRAM' and 'Kurram' in c and c != 'Division')]
    want = ['EPI Tech and LHWs', 'SUPERVISORY & TECHNICAL STAFF']; on = False; rws = []
    for r in PD['rows']:
        if 'h' in r:
            on = r['h'] in want
            if on: rws.append([(r['h'].upper(), {'fill': C['mint'], 'color': 'teal', 'bold': True, 'size': 10})] + [('', {'fill': C['mint']})] * (len(ci) + 1))
            continue
        if not on: continue
        rws.append([(r['k'].replace('EPI Teach', 'EPI Techs').strip(), {'bold': False})] + [(r['v'][i] or '–', {'bold': False}) for i in ci] + [(r['v'][-1] or '–', {'bold': True})])
    sl = dk.slide(); header(dk, sl, 'Operational profile: EPI technicians, LHWs and supervisory staff', f'Health workforce supporting {CAMP} in {NAME}, with the Division total for comparison', 3, source='Source: Divisional operational profile (district polio offices). L&C Kurram = Lower and Central Kurram. Blank or – = not reported.')
    table(sl, 0.5, 1.28, 8.6, ['Indicator'] + [cols[i] for i in ci] + ['Division'], rws, [3.6] + [1.2] * (len(ci) + 1), row_h=0.285, head_h=0.4, size=10, head_size=10, align=['l'] + ['c'] * (len(ci) + 1), zebra=False, first_bold=False)
    gv = lambda k: next((x for x in PD['rows'] if x.get('k') == k), None)
    nn = lambda v: float(str(v).replace(',', '')) if v and str(v).replace(',', '').replace('.', '').isdigit() else None
    lw, iv_, ne = gv('# LHWs in District'), gv('# LHWs Involved in SIAs'), gv('# UCs without EPI Center')
    msg = []
    try:
        a = sum(nn(lw['v'][i]) or 0 for i in ci); b = sum(nn(iv_['v'][i]) or 0 for i in ci)
        if a: msg.append([(f'{a:,.0f} LHWs work in {NAME} and {b:,.0f} ({b / a * 100:.0f}%) are involved in SIAs.', {'size': 12})])
        e = sum(nn(ne['v'][i]) or 0 for i in ci); msg.append([(f'{e:.0f} UCs in {NAME} have no EPI centre.', {'size': 12})])
    except Exception: pass
    vac = [f"{x['k'].strip()}" for x in PD['rows'] if x.get('k') in ('DPO (District Polio Officer)', 'DSC', 'NSTOP Officer') for i in ci if x['v'][i] in ('–', '')]
    if vac: msg.append([('Vacant posts: ' + ', '.join(vac) + '.', {'size': 12})])
    callout(sl, 9.3, 1.28, 3.55, 4.0, msg or [[('See the table for the workforce reported by the district polio office.', {'size': 12})]], 'What needs attention', 'gold', size=12)

    # ================================================================ 4 last two campaigns: grid helper
    def tgrid(sl, y, spec, row_h=0.34, size=10):
        nw = 2 * len(COLS); cw = (12.35 - 3.5) / nw
        groups = [('', 2)] + [(c, 2) for c in CN]; hdr = ['Indicator', 'Benchmark'] + [S1, S2] * len(COLS); rws = []
        for lab, bench, fn in spec:
            r = [(lab, {'bold': True, 'size': size, 'fill': 'FFFFFF'}), BF(bench)]
            for t in COLS:
                for k in range(2):
                    v = fn(t, k); v = v if isinstance(v, tuple) else (v, {}); o = dict(v[1])
                    if t == 'DIST': o['bold'] = True
                    r.append((v[0], o))
            rws.append(r)
        return table(sl, 0.5, y, 12.35, hdr, rws, [2.5, 1.0] + [1] * nw, row_h=row_h, head_h=0.34, size=size, head_size=9.5, floor=10, align=['l', 'c'] + ['c'] * nw, zebra=False, groups=groups, block_box=[(2 + 2 * i, 3 + 2 * i) for i in range(len(COLS))], group_fills=[C['teal']] * (len(COLS) + 1))
    LR = (L1, L2)
    def cagg(k, t):
        z = sel(ucs[LR[k]], t)
        g = lambda f: sum((x.get(f) or 0) for x in z)
        return {'n': len(z), 'tg': g('tg'), 'cv': g('cv'), 'rm': g('rm'), 'cm': g('cm'), 'sm': g('sm'), 'is': g('is'), 'iv': g('iv'), 'low95': sum(1 for x in z if x['tg'] and x['cv'] / x['tg'] < .95), 'ma': g('ma'), 'pa': g('pa')}
    CA = {(k, t): cagg(k, t) for k in (0, 1) for t in COLS}
    dv = lambda a, b: (a / b) if b else None
    sl = dk.slide(); header(dk, sl, f'Last two campaigns: coverage, {S1} and {S2}', f'Children covered as a share of the target in {NAME}; each tehsil shows both campaigns', 4, source='Source: control room data entered by UC. Same-day coverage = recorded missed children covered on the day. UCs below 40% same-day coverage are counted among UCs with missed children recorded.')
    tgrid(sl, 1.28, [('UCs', '', lambda t, k: nf(CA[k, t]['n'])), ('Target children', '', lambda t, k: nf(CA[k, t]['tg'])), ('Children covered', '', lambda t, k: nf(CA[k, t]['cv'])),
                     ('Coverage', '95% or more', lambda t, k: (pc(dv(CA[k, t]['cv'], CA[k, t]['tg']), 1), tone(dv(CA[k, t]['cv'], CA[k, t]['tg']), .95, .9))),
                     ('UCs below 95% coverage', '0', lambda t, k: (str(CA[k, t]['low95']), tone(CA[k, t]['low95'], 0, hi=False))),
                     ('Recorded missed children', '', lambda t, k: nf(CA[k, t]['rm'])),
                     ('Same-day coverage', '40% or more', lambda t, k: (pc(dv(CA[k, t]['cm'], CA[k, t]['rm'])), tone(dv(CA[k, t]['cm'], CA[k, t]['rm']), .4, .3))),
                     ('UCs below 40% same-day', '0', lambda t, k: (str(sum(1 for x in sel(ucs[LR[k]], t) if x['rm'] and x['cm'] / x['rm'] < .4)), tone(sum(1 for x in sel(ucs[LR[k]], t) if x['rm'] and x['cm'] / x['rm'] < .4), 0, hi=False)))], row_h=0.42)
    cc = CA[1, 'DIST']; c1 = CA[0, 'DIST']
    callout(sl, 0.5, 5.75, 12.35, 0.85, [[(f'{NAME} coverage was {pc(dv(c1["cv"], c1["tg"]), 1)} in {S1} and {pc(dv(cc["cv"], cc["tg"]), 1)} in {S2}. UCs below 95%: {c1["low95"]} in {S1}, {cc["low95"]} in {S2}. Same-day coverage of recorded missed children: {pc(dv(c1["cm"], c1["rm"]))} then {pc(dv(cc["cm"], cc["rm"]))} (benchmark 40%).', {'size': 12.5})]], 'Key message')

    sl = dk.slide(); header(dk, sl, f'Last two campaigns: missed children, {S1} and {S2}', 'Missed children recorded, covered later, and still missed; each tehsil shows both campaigns', 4, source='Covered missed = recorded missed children covered on the same day or on the catch-up day. Still missed = recorded missed not covered. Leftover = recorded leftover (LO) children not yet covered. Source: control room data.')
    def lo(k, t): return sum((x.get('lo') or 0) for x in sel(ucs[LR[k]], t))
    tgrid(sl, 1.28, [('Recorded missed', '', lambda t, k: nf(CA[k, t]['rm'])), ('Covered missed', '', lambda t, k: nf(CA[k, t]['cm'])),
                     ('% of recorded missed covered', '95% or more', lambda t, k: (pc(dv(CA[k, t]['cm'], CA[k, t]['rm'])), tone(dv(CA[k, t]['cm'], CA[k, t]['rm']), .95, .8))),
                     ('Still missed', '0', lambda t, k: nf(CA[k, t]['rm'] - CA[k, t]['cm'])),
                     ('Still missed, % of target', '', lambda t, k: pc(dv(CA[k, t]['rm'] - CA[k, t]['cm'], CA[k, t]['tg']), 1)),
                     ('Leftover recorded', '', lambda t, k: nf(lo(k, t)))], row_h=0.45)
    callout(sl, 0.5, 4.6, 12.35, 1.0, [[(f'{nf(cc["rm"] - cc["cm"])} recorded missed children in {NAME} were still not covered at the end of {S2} ({nf(c1["rm"] - c1["cm"])} in {S1}).', {'size': 12.5})]], 'Key message')

    # ---- UCs below 95% coverage (both campaigns)
    sl = dk.slide(); header(dk, sl, f'UCs below 95% coverage in {NAME}', f'Lowest coverage first; same-day coverage = recorded missed children covered on the day', 4, source='Source: control room data. Benchmark: coverage 95% or more and same-day coverage 40% or more in every UC.')
    for k, L in enumerate(LR):
        lu = sorted([x for x in ucs[L] if x['tg'] and x['cv'] / x['tg'] < .95], key=lambda x: x['cv'] / x['tg'])
        text(sl, 0.5 + k * 6.25, 1.25, 6.0, 0.3, f'{L.replace(" 2026", "")}: {len(lu)} UC' + ('s' if len(lu) != 1 else ''), 13, True, 'teal')
        if not lu:
            callout(sl, 0.5 + k * 6.25, 1.65, 6.0, 0.9, [[(f'Every UC in {NAME} reached 95% coverage in {L.replace(" 2026", "")}.', {'size': 12.5})]], 'Coverage', 'pass'); continue
        rws = [[tt_(x['u']), tt_(x['t']), nf(x['tg']), (pc(x['cv'] / x['tg']), tone(x['cv'] / x['tg'], .95, .9)), (pc(x['cm'] / x['rm']), tone(x['cm'] / x['rm'], .4, .3)) if x['rm'] else '–'] for x in lu[:14]]
        table(sl, 0.5 + k * 6.25, 1.62, 6.0, ['Union council', 'Tehsil', 'Target', 'Coverage', 'Same day'], rws, [1.9, 1.5, 0.8, 0.9, 0.9], row_h=0.34, head_h=0.4, size=10.5, head_size=10, align=['l', 'l', 'c', 'c', 'c'], zebra=False)
        if len(lu) > 14: text(sl, 0.5 + k * 6.25, 1.62 + 0.4 + 0.34 * 14 + 0.05, 6.0, 0.3, f'+ {len(lu) - 14} more UCs: see the backup slides', 10.5, False, 'muted', italic=True)

    # ---- ICM by tehsil
    ia = {}
    for k, L in enumerate(LR):
        for t in COLS:
            z = sel(rows_of('icm', L, DIST), t); g = lambda f: sum((x.get(f) or 0) for x in z)
            ia[k, t] = {'cl': g('cl'), 'seen': g('seen'), 'vac': g('vac'), 'ts': g('ts'), 'fm': g('fm'), 'ff': g('ff'), 'nt': g('nt'), 'tv': g('tv'), 'nth': g('nth'), 'ref': g('ref'), 'away': g('away'), 'poor': CA[k, t]['pa'], 'miss': CA[k, t]['ma']}
    sl = dk.slide(); header(dk, sl, f'Last two campaigns: ICM, {S1} and {S2}', 'Independent campaign monitoring; each tehsil shows both campaigns', 4, source='Recall = children vaccinated (by recall) ÷ children seen. FM seen = finger-marked ÷ children checked. NT = No Team (team did not visit); TVBMC = Team Visited but Missed the Child. Areas by UC: see backup slides.')
    tgrid(sl, 1.28, [('Clusters monitored', '', lambda t, k: nf(ia[k, t]['cl'])), ('Children seen', '', lambda t, k: nf(ia[k, t]['seen'])),
                     ('Recall vaccinated', '90% or more', lambda t, k: (pc(dv(ia[k, t]['vac'], ia[k, t]['seen']), 1), tone(dv(ia[k, t]['vac'], ia[k, t]['seen']), .9, .85))),
                     ('Finger mark seen', '90% or more', lambda t, k: (pc(dv(ia[k, t]['fm'], ia[k, t]['ts']), 1), tone(dv(ia[k, t]['fm'], ia[k, t]['ts']), .9, .85))),
                     ('Fake finger marking (FFM)', '0', lambda t, k: (nf(ia[k, t]['ff']), tone(ia[k, t]['ff'], 0, hi=False))),
                     ('No team visited (NT)', '0', lambda t, k: (nf(ia[k, t]['nt']), tone(ia[k, t]['nt'], 0, hi=False))),
                     ('Team visited, missed child (TVBMC)', '0', lambda t, k: (nf(ia[k, t]['tv']), tone(ia[k, t]['tv'], 0, hi=False))),
                     ('Poorly covered areas', '0', lambda t, k: (nf(ia[k, t]['poor']), tone(ia[k, t]['poor'], 0, hi=False))),
                     ('Missed areas', '0', lambda t, k: (nf(ia[k, t]['miss']), tone(ia[k, t]['miss'], 0, hi=False)))], row_h=0.4)

    # ---- LQAS and market survey
    lq = {L: [x for x in ucs[L] if x.get('lq')] for L in LR}
    ms = {L: next((x for x in d['ms'][L] if x['nm'] == DIST), None) for L in LR}
    sl = dk.slide(); header(dk, sl, 'Post campaign activities: LQAS and market survey', f'{NAME}, {S1} and {S2}', 4, source='LQAS: one lot per sampled UC (pass, intermediate, fail); benchmark every lot passes. Market survey has no programme benchmark; the working benchmark is 5% or less of children checked without a finger mark. Source: LQAS and market survey data.')
    card(sl, 0.5, 1.28, 6.5, 5.2); card_title(sl, 0.5, 1.28, 6.5, 'LQAS lots', 'Result by campaign and UCs that did not pass')
    y = 1.9
    for L in LR:
        z = lq[L]; p = sum(1 for x in z if x['lq'] == 'Pass'); i_ = sum(1 for x in z if x['lq'] == 'Intermediate'); f = [x for x in z if x['lq'] == 'Fail']
        text(sl, 0.7, y, 6.1, 0.3, f"{L.replace(' 2026', '')}: {len(z)} lots  ·  {p} pass, {i_} intermediate, {len(f)} fail" if z else f"{L.replace(' 2026', '')}: no LQAS lots in {NAME}", 12.5, True, 'teal'); y += 0.35
        nonp = [x for x in z if x['lq'] != 'Pass']
        if nonp:
            table(sl, 0.7, y, 6.1, ['Union council', 'Tehsil', 'Result', 'Missed found'], [[tt_(x['u']), tt_(x['t']), (x['lq'], {'fill': C['fail_s'] if x['lq'] == 'Fail' else C['watch_s'], 'color': 'fail' if x['lq'] == 'Fail' else 'watch', 'bold': True}), str(int(x.get('lm') or 0))] for x in nonp[:6]], [2.2, 1.7, 1.1, 1.1], row_h=0.3, head_h=0.34, size=10, head_size=9.5, align=['l', 'l', 'c', 'c'], zebra=False)
            y += 0.34 + 0.3 * min(6, len(nonp)) + 0.25
        else: y += 0.3
    card(sl, 7.2, 1.28, 5.65, 5.2); card_title(sl, 7.2, 1.28, 5.65, 'Market survey', 'Children checked for a finger mark at markets, facilities and other sites')
    rws = []
    for L in LR:
        m_ = ms[L]
        if m_ and m_['chk']:
            r_ = m_['miss'] / m_['chk']; rws.append([L.replace(' 2026', ''), nf(m_['sites']), nf(m_['chk']), nf(m_['miss']), (pc(r_, 1), tone(r_, .05, .1, hi=False))])
        else: rws.append([L.replace(' 2026', ''), '–', '–', '–', '–'])
    table(sl, 7.4, 1.95, 5.25, ['Campaign', 'Sites', 'Checked', 'No finger mark', 'Share'], rws, [1.2, 0.7, 0.9, 1.3, 0.9], row_h=0.4, head_h=0.45, size=11, zebra=False)
    m2 = ms[L2]
    if m2 and m2['chk']:
        rs = sorted([('Team did not visit', m2['nov']), ('Team missed child', m2['tmc']), ('Child away', m2['away']), ('Refused', m2['ref']), ('Other', m2['oth'])], key=lambda x: -x[1])
        text(sl, 7.4, 3.45, 5.2, 0.3, f'Reasons for no finger mark, {S2}', 12, True, 'teal')
        table(sl, 7.4, 3.8, 5.25, ['Reason', 'Children'], [[a, str(b)] for a, b in rs], [3.5, 1.5], row_h=0.34, head_h=0.38, size=10.5, zebra=False, align=['l', 'c'])
    else: text(sl, 7.4, 3.5, 5.2, 0.6, f'No market survey was recorded in {NAME} in {S2}.', 12, False, 'muted')

    # ================================================================ 5 surveillance
    tb = d['sv']['sv-sc'][0]['t']; bm = [None, None, 3, 1.6, 1, 80, 80, 90, 10, 3]
    pnum = lambda s: float(str(s).replace('%', '').replace(',', ''))
    sl = dk.slide(); header(dk, sl, f'AFP surveillance in {NAME}, 2026', 'Year to date, rates annualised to a full year; Division shown for comparison', 5, source='Source: EDCS line list, data as of 26 Nov 2026. Rates per 100,000 children under 15. Green meets the benchmark, red does not.')
    hdr = ['', 'AFP cases', 'NPAFP cases', 'NPAFP rate', 'True AFP rate', 'GBS rate', 'Stool adequacy', 'Notified ≤7 days', 'Investigated ≤48 h', 'NPEV %', 'Sabin-like %', 'Specimens']
    rws = []
    bench = [('Benchmark', {'bold': True, 'color': 'teal', 'fill': C['mint']}), ('', {'fill': C['mint']}), ('', {'fill': C['mint']})] + [(t, {'fill': C['mint'], 'color': 'teal', 'bold': True}) for t in ['3 or more', '1.6 or more', '1 or more', '80% or more', '80% or more', '90% or more', '10% or more', '3% or more']] + [('', {'fill': C['mint']})]
    mine = None
    for r in tb[1:]:
        if r[0].upper() == DIST or r[0].upper().startswith('DIVISION'):
            row = [r[0].replace('Division', 'Kohat Division')]
            for kx, v in enumerate(r[1:], 1):
                row.append(v if kx in (1, 2, 11) else (v, tone(pnum(v), bm[kx - 1])))
            if r[0].upper() == DIST: mine = r; rws.insert(0, row)
            else: rws.append(row)
    table(sl, 0.5, 1.28, 12.35, hdr, [bench] + rws, [1.5, 0.8, 0.9, 0.95, 0.95, 0.85, 1.0, 1.05, 1.1, 0.8, 0.95, 1.0], row_h=0.45, head_h=0.55, size=12, head_size=10.5, bold_last=True)
    low = []
    if mine:
        if pnum(mine[7]) < 80: low.append(f'notification within 7 days {mine[7]}')
        if pnum(mine[6]) < 80: low.append(f'stool adequacy {mine[6]}')
        if pnum(mine[8]) < 90: low.append(f'investigation within 48 hours {mine[8]}')
        if pnum(mine[10]) < 3: low.append(f'Sabin-like isolation {mine[10]}')
        if pnum(mine[9]) < 10: low.append(f'NPEV isolation {mine[9]}')
    callout(sl, 0.5, 3.6, 12.35, 1.5, [[(f'{NAME}: NPAFP rate {mine[3]} and true AFP rate {mine[4]}; ' + ('below benchmark: ' + '; '.join(low) + '.' if low else 'all indicators meet the benchmarks.'), {'size': 13})]] if mine else [[('No AFP row for this district.', {'size': 13})]], 'Key message', 'teal')
    trend = d['sv']['sv-sc'][1]['t']
    text(sl, 0.5, 5.2, 8, 0.3, 'Kohat Division, trend by year', 12.5, True, 'teal')
    table(sl, 0.5, 5.5, 8.5, ['Year', 'AFP cases', 'NPAFP rate', 'Stool adequacy', 'Notified ≤7 d', 'Investigated ≤48 h'], [[r[i] for i in (0, 1, 2, 5, 6, 7)] for r in trend[1:]][:2], [1.5, 0.9, 0.9, 1.1, 1.1, 1.3], row_h=0.3, head_h=0.34, size=10.5, head_size=9.5)

    # ---- ES
    es = d['sv']['sv-es'][1]['t'][1:]; mt = d['sv']['sv-es'][2]['t']; site_dist = {r[0]: r[1] for r in es}
    mydist = [s for s, dd in site_dist.items() if dd.upper() == DIST]
    sl = dk.slide(); header(dk, sl, f'Environmental surveillance in {NAME}', 'Sewage sampling site and monthly results, 2024 to 2026', 6, source='Source: National ES results file (data to 4 Dec 2026, last result 11 Nov). WPV1 and cVDPV in red; Sabin-like (SL) and NPEV in green and teal; NVI = no virus isolated; n/c = not collected; blank = month not yet reported.')
    if not mydist:
        callout(sl, 0.5, 1.4, 12.35, 1.1, [[(f'{NAME} has no environmental surveillance site. The four Division sites are in ' + ', '.join(sorted({v for v in site_dist.values()})) + '.', {'size': 13})]], 'No ES site', 'gold')
        ih = 4.0; iw = ih * 1392 / 738
        sl.shapes.add_picture(os.path.join(HERE, 'maps', 'es_map.jpg'), Inches(0.5), Inches(2.7), Inches(iw), Inches(ih - 0.1))
    else:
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
            site, yr = r[0].rsplit(' - ', 1)
            if site in mydist: byk[yr] = r[1:]
        rws = [[(yr, {'bold': True, 'fill': {'2024': C['grey'], '2025': C['teal3'], '2026': C['teal']}[yr], 'color': 'white', 'align': 'c', 'size': 14}), (mydist[0], {'bold': True})] + [cellfor(x) for x in byk.get(yr, [''] * 12)] for yr in ('2024', '2025', '2026')]
        table(sl, 0.5, 1.3, 12.35, ['Year', 'Site'] + ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], rws, [0.7, 1.2] + [0.85] * 12, row_h=0.5, head_h=0.36, size=9, head_size=10.5, zebra=False, floor=9)
        y26 = [r for r in es if r[0] in mydist and r[2].startswith('2026')]
        wp = sum(int(r[8]) for r in y26); n26 = sum(int(r[3]) for r in y26)
        allw = {r[2]: r[8] for r in es if r[0] in mydist}
        kpi(sl, 0.5, 3.4, 3.0, 1.3, str(n26), 'Samples in 2026', 'data to November'); kpi(sl, 3.7, 3.4, 3.0, 1.3, str(wp), 'WPV1-positive samples, 2026', '', tone='fail' if wp else 'pass')
        callout(sl, 6.9, 3.4, 5.95, 1.3, [[(f'WPV1-positive samples at the {mydist[0]} site by year: ' + ', '.join(f'{k.replace("*", "")}: {v}' for k, v in sorted(allw.items())) + '. No cVDPV detected.', {'size': 12})]], 'Key message', 'fail' if any(int(v) for v in allw.values()) else 'pass')

    # ================================================================ 7 pre-campaign: readiness by tehsil
    rdy = rows_of('rdy', CAMP, DIST)
    def ravg(t, k):
        z = [x['v'][K.index(k)] for x in sel(rdy, t) if x['v'][K.index(k)] is not None]; return sum(z) / len(z) / 100 if z else None
    sl = dk.slide(); header(dk, sl, f'{CAMP} pre-campaign status: NEAP readiness', f'Share of UCs meeting each readiness requirement in {NAME}, by tehsil', 7, source=f'Source: NEAP readiness, {CAMP}. Each figure is the average over the UCs of the tehsil. Green meets the benchmark (100%; 80% for local, government accountable and female teams), red does not.')
    rws = []
    for k, lab, grp, b in RIND:
        r = [(grp, {'color': 'teal', 'bold': True, 'size': 9.5, 'fill': C['mint']}), (lab, {'bold': False, 'size': 10.5}), (f'{b*100:.0f}%', {'fill': C['mint'], 'color': 'teal', 'bold': True})]
        for t in COLS:
            v = ravg(t, k); o = tone(v, b - 1e-9) if v is not None else {}
            if t == 'DIST': o = {**o, 'bold': True}
            r.append((pc(v) if v is not None else '–', o))
        rws.append(r)
    cwid = 4.3 / (NT + 1)
    table(sl, 0.5, 1.28, 8.9, ['Group', 'Requirement', 'Benchmark'] + CN, rws, [1.2, 2.75, 0.9] + [cwid] * (NT + 1), row_h=0.375, head_h=0.45, size=10.5, head_size=10, zebra=False, align=['l', 'l'] + ['c'] * (NT + 2), first_bold=True)
    rv = lambda k: ravg('DIST', k)
    short = [(lab, rv(k)) for k, lab, g, b in RIND if rv(k) is not None and rv(k) < b - 1e-9]
    short.sort(key=lambda x: x[1])
    msg = [[(f'{lab}: {pc(v)}.', {'size': 12})] for lab, v in short[:5]] or [[('All readiness requirements are met in every tehsil.', {'size': 12})]]
    callout(sl, 9.6, 1.28, 3.25, 5.0, msg, 'Below benchmark', 'fail' if short else 'pass', size=12)

    # ---- UC gaps (main: top 24)
    GK = [('aic', 'AICs trained', 1), ('team', 'Teams trained', 1), ('fv', 'Micro plan validated', 1), ('govt', 'Govt member teams', .8), ('female', 'Female member teams', .8)]
    def gaps(x):
        return [(lab, x['v'][K.index(k)] / 100) for k, lab, b in GK if x['v'][K.index(k)] is not None and x['v'][K.index(k)] / 100 < b - 1e-9]
    gl = sorted([(x, gaps(x)) for x in rdy if gaps(x)], key=lambda z: (-len(z[1]), min(v for _, v in z[1])))
    def ucrow(x, g):
        r = [tt_(x['u']), tt_(x['t'])]
        for k, lab, b in GK:
            v = x['v'][K.index(k)]; v = v / 100 if v is not None else None
            r.append((pc(v), tone(v, b - 1e-9)) if v is not None else '–')
        return r
    GH = ['Union council', 'Tehsil'] + [lab for _, lab, _ in GK]; GW = [1.75, 1.55, 0.85, 0.85, 0.9, 0.9, 0.9]
    def gap_slide(title, chunk, sub, per=13):
        sl = dk.slide(); header(dk, sl, title, sub, 7, source=f'Source: NEAP readiness, {CAMP}. Red = below benchmark (100%; 80% for government accountable and female teams). Sorted by number of gaps.')
        for k in range(2):
            part = chunk[k * per:(k + 1) * per]
            if part: table(sl, 0.5 + k * 6.25, 1.28, 6.1, GH, [ucrow(x, g) for x, g in part], GW, row_h=0.36, head_h=0.55, size=10, head_size=9, align=['l', 'l'] + ['c'] * 5, zebra=False)
        return sl
    if gl:
        gap_slide(f'{CAMP} pre-campaign status: UCs with gaps', gl[:26], f'{len(gl)} of {len(rdy)} UCs in {NAME} are below benchmark on at least one requirement' + (f'; the 26 with most gaps are shown' if len(gl) > 26 else ''))
    else:
        sl = dk.slide(); header(dk, sl, f'{CAMP} pre-campaign status: UCs with gaps', None, 7)
        callout(sl, 0.5, 1.5, 12.35, 1.2, [[(f'Every UC in {NAME} meets the readiness benchmarks.', {'size': 14})]], 'Readiness', 'pass')

    # ---- AIC / UCMO training by tehsil
    ai = [x for x in DATA['aict'] if x['r'] == CAMP and x['D'] == DIST]; ac = rows_of('aicc', CAMP, DIST)
    def aagg(t):
        z = [x for x in ai if t == 'DIST' or tn(x['T']) == t]; a_ = sel(ac, t)
        return {'sess': len(z), 'ucs': len({u for x in z for u in str(x['u']).split(':') if u}), 'e': sum(x['e'] for x in z), 'a': sum(x['a'] for x in z), 'f': sum(x['f'] for x in z), 'aic': sum(x['n'] for x in a_), 'g': sum(x['g'] for x in a_), 'fe': sum(x['f'] for x in a_)}
    A = {t: aagg(t) for t in COLS}; at = A['DIST']
    sl = dk.slide(); header(dk, sl, f'{CAMP} pre-campaign status: AIC and UCMO trainings', f'Monitored training sessions, attendance and composition of area in-charges in {NAME}', 7, source=f'Source: AIC/UCMO training monitoring and NEAP, {CAMP}. Attendance benchmark 90%; government accountable and female AICs benchmark 80%. Figures cover sessions monitored so far.')
    gA = lambda t: dv(A[t]['g'], A[t]['aic']); fA = lambda t: dv(A[t]['fe'], A[t]['aic'])
    ks = [(nf(at['sess']), 'Sessions monitored', f"{nf(at['ucs'])} UCs covered", None), (pc(dv(at['a'], at['e'])), 'Attendance', f"{nf(at['a'])} of {nf(at['e'])} expected", ('pass' if at['e'] and at['a'] / at['e'] >= .9 else 'fail') if at['e'] else None), (pc(dv(at['f'], at['a'])), 'Female participants', 'of those attending', None), (pc(gA('DIST')), 'Government accountable AICs', 'benchmark 80%', ('pass' if (gA('DIST') or 0) >= .8 else 'fail')), (pc(fA('DIST')), 'Female AICs', 'benchmark 80%', ('pass' if (fA('DIST') or 0) >= .8 else 'fail'))]
    for i, (v, l, sb, tn_) in enumerate(ks): kpi(sl, 0.5 + i * 2.5, 1.28, 2.35, 1.2, v, l, sb, tone=tn_)
    rws = [[BF('Benchmark'), BF(''), BF(''), BF(''), BF(''), BF('90% or more'), BF(''), BF('80% or more'), BF('80% or more')]]
    for t, cn in zip(COLS, CN):
        a = A[t]; ra = dv(a['a'], a['e'])
        r_ = [cn, nf(a['ucs']), nf(a['sess']), nf(a['e']), nf(a['a']), (pc(ra), tone(ra, .9, .8)) if ra is not None else '–', pc(dv(a['f'], a['a'])) if a['a'] else '–', (pc(gA(t)), tone(gA(t), .8, .6)) if gA(t) is not None else '–', (pc(fA(t)), tone(fA(t), .8, .6)) if fA(t) is not None else '–']
        rws.append([(x[0], {**x[1], 'fill': x[1].get('fill') or 'E4EEEC', 'bold': True}) if (t == 'DIST' and isinstance(x, tuple)) else ((x, TOT) if t == 'DIST' else x) for x in r_])
    table(sl, 0.5, 2.65, 8.5, ['Tehsil', 'UCs covered', 'Sessions', 'Expected', 'Attended', 'Attendance', 'Female participants', 'Govt accountable AICs', 'Female AICs'], rws, [1.4, 0.8, 0.8, 0.85, 0.85, 0.95, 0.95, 1.1, 0.9], row_h=0.34, head_h=0.55, size=10.5, head_size=9, zebra=False)
    card(sl, 9.2, 2.65, 3.65, 2.95); card_title(sl, 9.2, 2.65, 3.65, 'AIC and UCMO training attendance', 'Benchmark 90%')
    bar_chart(sl, 9.25, 3.3, 3.55, 2.25, CN, [('Attendance', [dv(A[t]['a'], A[t]['e']) or 0 for t in COLS])], [C['teal2']], fmt='0%', vmin=0.5, vmax=1.0, major=0.25, legend=False, lsize=9, gap=40, font=9)
    lowa = [cn for t, cn in zip(TEH, TN) if A[t]['e'] and A[t]['a'] / A[t]['e'] < .9]
    callout(sl, 0.5, 5.8, 12.35, 0.8, [[(f'AIC/UCMO training attendance in {NAME} is {pc(dv(at["a"], at["e"]))}' + (f' (below 90% in {", ".join(lowa)})' if lowa else ' (90% or more in every tehsil)') + f'. Government accountable AICs are {pc(gA("DIST"))} and female AICs {pc(fA("DIST"))} of {nf(at["aic"])} AICs (benchmark 80%).', {'size': 12})]] if at['e'] else [[(f'No AIC/UCMO training has been monitored yet in {NAME}. Government accountable AICs {pc(gA("DIST"))}, female AICs {pc(fA("DIST"))} of {nf(at["aic"])} AICs (benchmark 80%).', {'size': 12})]], 'Key message')

    # ---- team trainings by tehsil
    tt = [x for x in DATA['tt'] if x['r'] == CAMP and x['D'] == DIST]
    def tagg(t):
        z = [x for x in tt if t == 'DIST' and x['T'] is None] or [x for x in tt if t != 'DIST' and tn(x['T']) == t]
        if t == 'DIST' and not z: z = [x for x in tt if x['T']]
        return {k: sum((x.get(k) or 0) for x in z) for k in ('s', 'uc', 'exp', 'pa', 'fe')}
    T = {t: tagg(t) for t in COLS}; tdv = T['DIST']
    gT = lambda t: ravg(t, 'govt'); fT = lambda t: ravg(t, 'female'); trT = lambda t: ravg(t, 'team')
    sl = dk.slide(); header(dk, sl, f'{CAMP} pre-campaign status: team trainings', f'Monitored team training sessions, attendance and composition of mobile teams in {NAME}', 7, source=f'Source: team training monitoring and NEAP readiness, {CAMP}. Attendance benchmark 90%; government accountable and female teams benchmark 80%.')
    ks = [(nf(tdv['s']), 'Sessions monitored', f"{nf(tdv['uc'])} UCs covered", None), (pc(dv(tdv['pa'], tdv['exp'])), 'Attendance', f"{nf(tdv['pa'])} of {nf(tdv['exp'])} expected", ('pass' if tdv['exp'] and tdv['pa'] / tdv['exp'] >= .9 else 'fail') if tdv['exp'] else None), (pc(dv(tdv['fe'], tdv['pa'])), 'Female participants', 'of those attending', None), (pc(gT('DIST')), 'Teams with govt member', 'benchmark 80%', 'pass' if (gT('DIST') or 0) >= .8 else 'fail'), (pc(fT('DIST')), 'Teams with female member', 'benchmark 80%', 'pass' if (fT('DIST') or 0) >= .8 else 'fail')]
    for i, (v, l, sb, tn_) in enumerate(ks): kpi(sl, 0.5 + i * 2.5, 1.28, 2.35, 1.2, v, l, sb, tone=tn_)
    rws = [[BF('Benchmark'), BF(''), BF(''), BF(''), BF(''), BF('90% or more'), BF(''), BF('100%'), BF('80% or more'), BF('80% or more')]]
    for t, cn in zip(COLS, CN):
        a = T[t]; ra = dv(a['pa'], a['exp'])
        r_ = [cn, nf(a['uc']) if a['uc'] else '–', nf(a['s']) if a['s'] else '–', nf(a['exp']) if a['exp'] else '–', nf(a['pa']) if a['pa'] else '–', (pc(ra), tone(ra, .9, .8)) if ra is not None else 'Not monitored', pc(dv(a['fe'], a['pa'])) if a['pa'] else '–', (pc(trT(t)), tone(trT(t), 1 - 1e-9, .8)) if trT(t) is not None else '–', (pc(gT(t)), tone(gT(t), .8, .6)) if gT(t) is not None else '–', (pc(fT(t)), tone(fT(t), .8, .6)) if fT(t) is not None else '–']
        rws.append([(x[0], {**x[1], 'fill': x[1].get('fill') or 'E4EEEC', 'bold': True}) if (t == 'DIST' and isinstance(x, tuple)) else ((x, TOT) if t == 'DIST' else x) for x in r_])
    table(sl, 0.5, 2.65, 8.9, ['Tehsil', 'UCs covered', 'Sessions', 'Expected', 'Attended', 'Attendance', 'Female participants', 'Teams trained (NEAP)', 'Teams with govt member', 'Teams with female member'], rws, [1.3, 0.75, 0.75, 0.8, 0.8, 0.9, 0.9, 0.95, 1.0, 1.0], row_h=0.34, head_h=0.55, size=10.5, head_size=9, zebra=False)
    card(sl, 9.55, 2.65, 3.3, 2.95); card_title(sl, 9.55, 2.65, 3.3, 'Team training attendance', 'Benchmark 90%')
    bar_chart(sl, 9.6, 3.3, 3.2, 2.25, CN, [('Attendance', [dv(T[t]['pa'], T[t]['exp']) or 0 for t in COLS])], [C['gold']], fmt='0%', vmin=0, vmax=1.0, major=0.25, legend=False, lsize=9, gap=40, font=9)
    callout(sl, 0.5, 5.8, 12.35, 0.8, [[((f'Team training attendance in {NAME} is {pc(dv(tdv["pa"], tdv["exp"]))} ({nf(tdv["s"])} sessions monitored). ' if tdv['exp'] else f'Team training has not been monitored yet in {NAME}. ') + f'Teams trained (NEAP) {pc(trT("DIST"))}; teams with a government accountable member {pc(gT("DIST"))} and with a female member {pc(fT("DIST"))}, against an 80% benchmark.', {'size': 12})]], 'Key message')

    # ---- MPQA
    mp = {r: rows_of('mpq', r, DIST) for r in (L1, L2, CAMP)}
    def res(x): return 'Pass' if x['mp'] >= 90 else ('Intermediate' if x['mp'] >= 70 else 'Fail')
    sl = dk.slide(); header(dk, sl, 'Micro plan quality assessment (MPQA)', f'{NAME}: last two campaigns compared with {CAMP}', 7, source=f'Source: MPQA, {S1}, {S2} and {CAMP}. Pass = micro plan score 90 or more; intermediate 70 to 89; fail below 70. Benchmark: every UC assessed passes.')
    rws = [[BF('Benchmark'), BF(''), BF('All pass'), BF(''), BF(''), BF('90 or more'), BF('90 or more'), BF('90 or more')]]
    for r in (L1, L2, CAMP):
        z = mp[r]; p = sum(1 for x in z if res(x) == 'Pass'); i_ = sum(1 for x in z if res(x) == 'Intermediate'); f = len(z) - p - i_; av = lambda k: sum(x[k] for x in z) / len(z) if z else None
        rws.append([r.replace(' 2026', ''), nf(len(z)), (f'{p}', {'bold': True}), f'{i_}', (f'{f}', tone(f, 0, hi=False)) if z else '–', (f"{av('mp'):.1f}", tone(av('mp'), 90, 80)) if z else '–', (f"{av('ds'):.1f}", tone(av('ds'), 90, 80)) if z else '–', (f"{av('fv'):.1f}", tone(av('fv'), 90, 80)) if z else '–'])
    table(sl, 0.5, 1.28, 8.6, ['Campaign', 'UCs assessed', 'Pass', 'Intermediate', 'Fail', 'Micro plan score', 'Desk review score', 'Field validation score'], rws, [1.2, 0.9, 0.7, 1.0, 0.7, 1.05, 1.05, 1.1], row_h=0.4, head_h=0.55, size=11, head_size=9.5, zebra=False)
    cur = sorted(mp[CAMP], key=lambda x: x['mp']); lowm = [x for x in cur if x['mp'] < 90]
    # by tehsil, current campaign
    rws = []
    for t, cn in zip(COLS, CN):
        z = sel(cur, t); n_all = len(sel(rdy, t)); p = sum(1 for x in z if res(x) == 'Pass'); i_ = sum(1 for x in z if res(x) == 'Intermediate'); f = len(z) - p - i_
        r_ = [cn, nf(n_all), nf(len(z)), str(p), str(i_), str(f), f"{sum(x['mp'] for x in z) / len(z):.1f}" if z else '–']
        rws.append([(x, TOT) for x in r_] if t == 'DIST' else r_)
    text(sl, 0.5, 3.75, 8, 0.3, f'{CS} by tehsil', 12.5, True, 'teal')
    table(sl, 0.5, 4.1, 8.6, ['Tehsil', 'UCs', 'Assessed', 'Pass', 'Intermediate', 'Fail', 'Average score'], rws, [1.8, 0.8, 1.0, 0.8, 1.2, 0.8, 1.2], row_h=0.34, head_h=0.38, size=10.5, zebra=False)
    na = len(rdy) - len(cur)
    callout(sl, 9.3, 1.28, 3.55, 5.0, [[(f'{CS}: {len(cur)} of {len(rdy)} UCs in {NAME} assessed so far; {sum(1 for x in cur if x["mp"] >= 90)} passed.', {'size': 12})], [(f'Below 90: ' + (', '.join(f"{tt_(x['u'])} ({x['mp']:.1f})" for x in lowm) if lowm else 'none') + '.', {'size': 12})], [(f'{na} UCs are not assessed yet.' if na else 'All UCs assessed.', {'size': 12})]], 'UCs to improve', 'gold', size=12)
    if lowm:
        lab = d['mpqi']
        sl = dk.slide(); header(dk, sl, f'{CAMP} MPQA: intermediate and failed micro plans in {NAME}', f'{len(lowm)} UC' + ('s' if len(lowm) > 1 else '') + ' scored below 90; checks with a shortfall (score below 100)', 7, source=f'Source: MPQA, {CAMP}. Desk = micro plan desk review; Field = field validation. A shortfall is a score below 100 on that check.')
        rws = []
        for x in lowm[:12]:
            iss = '; '.join(f"{lab[k]['l']} ({v:.0f}%)" for k, v in enumerate(x.get('s') or []) if v is not None and v < 100)
            rws.append([tt_(x['u']), tt_(x['t']), (f"{x['mp']:.1f}", tone(x['mp'], 90, 70)), (res(x), {'fill': C['fail_s'] if x['mp'] < 70 else C['watch_s'], 'color': 'fail' if x['mp'] < 70 else 'watch', 'bold': True}), f"{x['ds']:.0f}", (f"{x['fv']:.0f}", tone(x['fv'], 90, 80)), (iss or '–', {'align': 'l', 'size': 9})])
        table(sl, 0.5, 1.28, 12.35, ['Union council', 'Tehsil', 'Score', 'MPQA result', 'Desk', 'Field', 'Issues identified (score)'], rws, [1.5, 1.3, 0.6, 1.0, 0.5, 0.5, 6.0], row_h=0.5, head_h=0.4, size=10, head_size=9.5, align=['l', 'l', 'c', 'c', 'c', 'c', 'l'], zebra=False, floor=9)

    # ================================================================ gaps and support
    sl = dk.slide(); header(dk, sl, f'Before {CAMP} starts on 12 December: gaps and support requested', f'Drawn from the {NAME} readiness, training and campaign data. For discussion by the District Readiness Meeting.', 7)
    def lst(items, n=6): return ', '.join(items[:n]) + (f' and {len(items) - n} more' if len(items) > n else '')
    gaps_ = []
    tl = [cn for t, cn in zip(TEH, TN) if (trT(t) or 1) < 1]
    gaps_.append(('Complete team training', f'Teams trained (NEAP) {pc(trT("DIST"))}' + (f'; below 100% in {", ".join(tl)}.' if tl else '.') + (f' Team training attendance {pc(dv(tdv["pa"], tdv["exp"]))}.' if tdv['exp'] else ''), 'fail' if (trT('DIST') or 1) < 1 else 'pass'))
    gg = [cn for t, cn in zip(TEH, TN) if (gT(t) or 1) < .8]
    gaps_.append(('Government accountable members', f'Teams with a government accountable member {pc(gT("DIST"))} (80% benchmark)' + (f'; below 80% in {", ".join(gg)}.' if gg else '.') + f' Government accountable AICs {pc(gA("DIST"))}.', 'fail' if (gT('DIST') or 1) < .8 or (gA('DIST') or 1) < .8 else 'pass'))
    ff = [cn for t, cn in zip(TEH, TN) if (fT(t) or 1) < .8]
    gaps_.append(('Female team members and AICs', f'Teams with a female member {pc(fT("DIST"))}' + (f'; below 80% in {", ".join(ff)}.' if ff else '.') + f' Female AICs {pc(fA("DIST"))} of {nf(at["aic"])} AICs.', 'fail' if (fT('DIST') or 1) < .8 or (fA('DIST') or 1) < .8 else 'pass'))
    gaps_.append(('AIC and UCMO training', (f'Attendance {pc(dv(at["a"], at["e"]))} against 90%' + (f'; below 90% in {", ".join(lowa)}.' if lowa else '.')) if at['e'] else 'No AIC/UCMO training has been monitored yet; complete and monitor it before 12 December.', 'watch' if not at['e'] or at['a'] / at['e'] < .9 else 'pass'))
    gaps_.append(('Micro plans', ((f'{len(lowm)} UCs scored below 90% on MPQA: ' + lst([tt_(x['u']) for x in lowm]) + '.') if lowm else 'All UCs assessed passed MPQA.') + (f' {na} UCs not yet assessed.' if na else ''), 'watch' if lowm or na else 'pass'))
    lu2 = [x for x in ucs[L2] if x['tg'] and x['cv'] / x['tg'] < .95]
    gaps_.append(('Coverage and monitoring', f'{len(lu2)} UCs below 95% coverage in {S2}' + (': ' + lst([tt_(x['u']) for x in sorted(lu2, key=lambda x: x['cv'] / x['tg'])]) + '.' if lu2 else '.') + f' {len([x for x in lq[L2] if x["lq"] == "Fail"])} UCs failed LQAS in {S2}. ICM: {ia[1, "DIST"]["poor"]} poorly covered and {ia[1, "DIST"]["miss"]} missed areas.', 'watch'))
    for i, (t, s, tn_) in enumerate(gaps_):
        col = i % 2; row = i // 2; x = 0.5 + col * 6.2; y = 1.3 + row * 1.3
        card(sl, x, y, 6.0, 1.18); rect(sl, x, y, 0.09, 1.18, C['fail'] if tn_ == 'fail' else (C['watch'] if tn_ == 'watch' else C['pass_']))
        text(sl, x + 0.25, y + 0.08, 5.6, 0.3, t, 13.5, True, 'teal'); text(sl, x + 0.25, y + 0.4, 5.6, 0.75, s, 11, False, 'ink')
    callout(sl, 0.5, 5.3, 12.35, 1.3, [[('Support requested from the ' + chair + ': ', {'bold': True, 'size': 12.5}), (f'nominate government staff to fill team and AIC positions where the share is below 80%; help recruit women team members and AICs{(" in " + ", ".join(ff)) if ff else ""}; support the remaining trainings and micro plan validation before 12 December; and direct the district team to revisit the UCs below 95% coverage and the UCs that failed LQAS in {S2}.', {'size': 12.5})]], 'Decisions and support', 'gold')

    # ================================================================ backup
    sl = dk.slide(); rect(sl, 0, 0, W, H, C['teal']); rect(sl, 0.9, 2.6, 0.1, 1.6, C['gold'])
    text(sl, 1.2, 2.5, 10, 1.0, 'Backup slides', 48, True, 'white')
    text(sl, 1.2, 3.55, 10.5, 1.2, ['All UCs with readiness gaps', 'UC list: target, AICs and teams', f'ICM maps: poorly covered and missed areas by UC in {NAME}'], 18, False, 'A9D8CF', spacing=4)
    rect(sl, 0, H - 0.22, W, 0.22, C['gold'])
    if len(gl) > 26:
        rest = gl[26:]; n = 0
        while rest:
            n += 1; chunk = rest[:26]; rest = rest[26:]
            gap_slide(f'Backup: UCs with readiness gaps (continued {n})', chunk, f'{NAME}; UCs ranked {26 + (n - 1) * 26 + 1} onward')
    # UC profile table
    allp = sorted(prof, key=lambda x: (tn(x['t']), x['u'])); per = 20
    for pg in range(0, len(allp), per * 2):
        sl = dk.slide(); header(dk, sl, f'Backup: UC list, target children, AICs and teams' + (f' ({pg // (per * 2) + 1})' if len(allp) > per * 2 else ''), f'{NAME}, {CAMP}', 7, source=f'Source: NEAP, {CAMP}.')
        for k in range(2):
            part = allp[pg + k * per: pg + (k + 1) * per]
            if part: table(sl, 0.5 + k * 6.25, 1.28, 6.1, ['Union council', 'Tehsil', 'Target', 'AICs', 'Mobile', 'Fixed', 'Transit'], [[x['u'].title(), tt_(x['t']), nf(x['hh']), str(x['aic']), str(x['mob']), str(x['fix']), str(x['tr'])] for x in part], [1.9, 1.3, 0.8, 0.6, 0.7, 0.6, 0.7], row_h=0.255, head_h=0.35, size=9, head_size=9, align=['l', 'l', 'c', 'c', 'c', 'c', 'c'], zebra=False, floor=9)
    for kind, lab in (('pa', 'poorly covered areas'), ('ma', 'missed areas')):
        camps = [L1, L2]; data, rows = pcr3.icm_rows_blocked(DIST, camps, kind)
        ttl_ = f'Backup: UCs with {lab}, {S1} and {S2}'
        sl = dk.slide(); header(dk, sl, ttl_, 'Spot colour = campaign; number in the spot = areas found; bigger spot = more areas. UCs grouped by tehsil', 4, source='Source: ICM data. Areas = clusters found by independent monitors; most areas first. – = not listed in that campaign.')
        if not rows:
            callout(sl, 0.6, 1.5, 12.1, 1.0, [[(f'No {lab} were recorded in {NAME} in the two campaigns.', {'size': 14})]], 'ICM', 'pass'); continue
        fn, ratio = pcr3.icm_map(DIST, camps, kind, data)
        mw = min(5.6, 4.9 * ratio); mh = mw / ratio
        sl.shapes.add_picture(fn, Inches(0.45), Inches(1.3), Inches(mw), Inches(mh))
        lx = 0.5; ly = 1.3 + mh + 0.08
        for ci_, c in enumerate(camps):
            rect(sl, lx, ly + 0.04, 0.16, 0.16, pcr3.ICOL[ci_][1:], shape=MSO_SHAPE.OVAL); text(sl, lx + 0.22, ly - 0.01, 1.4, 0.3, c.replace(' 2026', ''), 10.5, False, 'muted'); lx += 1.45
        x0 = 0.45 + mw + 0.3; w = 12.9 - x0
        text(sl, x0, 1.25, w, 0.45, f'{len(rows)} UCs: ' + ', '.join(f'{c.replace(" 2026", "")} {sum(x[kind] for x in data[c])} areas in {len(data[c])} UCs' for c in camps), 11, True, 'teal')
        per = 16
        pcr3.icm_panels(sl, x0, 1.75, w, rows[:per * 2], camps, DIST, per, 2, allrows=rows, total=len(rows) <= per * 2)
        rest = rows[per * 2:]; n = 0
        while rest:
            n += 1; sl2 = dk.slide(); header(dk, sl2, ttl_ + f' (continued {n})', 'UCs grouped by tehsil, most areas first', 4, source='Source: ICM data. – = not listed in that campaign.')
            chunk = rest[:60]; rest = rest[60:]
            pcr3.icm_panels(sl2, 0.45, 1.3, 12.4, chunk, camps, DIST, 20, 3, rh=0.235, allrows=rows, total=not rest)
    os.makedirs(os.path.join(HERE, 'out'), exist_ok=True)
    out = os.path.join(HERE, 'out', f'District_Readiness_{DIST}.pptx'); dk.save(out)
    open(os.path.join(ROOT, 'decks', f'{DIST}_dtf.pptx.txt'), 'w').write(base64.b64encode(open(out, 'rb').read()).decode())
    print('saved', DIST, dk.n, 'slides', flush=True)


if __name__ == '__main__':
    for D_ in (sys.argv[1:] or DS): build(D_)
