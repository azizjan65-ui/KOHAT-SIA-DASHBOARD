"""NID Dec pre-campaign readiness section for the Post Campaign and Pre-Campaign Readiness decks.
Appends a divider and five slides (NEAP readiness, AIC/UCMO trainings, team trainings, MPQA, MPQA issues)
to an existing PCR deck. Data: tools/dtf/dtf_data.json (python3 tools/dtf/extract.py). Area ALL or a district name."""
import json, os, sys, copy
sys.path.insert(0, os.path.dirname(__file__))
from lib import *
HERE = os.path.dirname(os.path.abspath(__file__))
d = json.load(open(os.path.join(HERE, 'dtf_data.json')))
D = d['D']; N = [x.title() for x in D]; NN = N + ['Division']
CAMP = d['CAMP']; CS = CAMP.replace(' 2026', ''); L1, L2 = d['LAST2']; S1, S2 = L1.replace(' 2026', ''), L2.replace(' 2026', '')
pc = lambda v, p=1: '–' if v is None else f'{v*100:.{p}f}%'
nf = lambda v: '–' if v is None else f'{int(round(v)):,}'
BF = lambda t: (t, {'fill': C['mint'], 'color': 'teal', 'bold': True})
DIVF = {'fill': 'E4EEEC', 'bold': True}
rd = d['rdy']; K = d['rdyKeys']; aic = d['aict']; ac = d['aicc']; ttd = {x['nm']: x for x in d['tt']}
RIND = [('dpec', 'DPEC held in time', 'Coordination', 1), ('dc', 'DC attended', 'Coordination', 1), ('dho', 'DHO attended', 'Coordination', 1), ('must', 'Must members attended', 'Coordination', 1), ('ucmo', 'UCMO present', 'UC level', 1), ('ucsec', 'UC secretary present', 'UC level', 1), ('aic', 'AICs trained', 'Preparedness', 1), ('team', 'Teams trained', 'Preparedness', 1), ('fv', 'Micro plan field validated', 'Preparedness', 1), ('adult', 'Team members all above 18 years', 'Team composition', 1), ('local', 'Teams with local members', 'Team composition', .8), ('govt', 'Teams with a government accountable member', 'Team composition', .8), ('female', 'Teams with female members', 'Team composition', .8)]

def section(pres, area, footer, first_no):
    lay = [l for l in pres.slide_layouts if l.name == 'Blank'][0]
    dk = Deck.__new__(Deck); dk.p = pres; dk.blank = lay; dk.footer = footer; dk.n = first_no - 1
    IDX = list(range(5)) + [5] if area == 'ALL' else [D.index(area.upper()), 5]
    L = [NN[i] for i in IDX]; ref = IDX[0] if area != 'ALL' else 5
    where = 'Kohat Division' if area == 'ALL' else area.title()
    dv = lambda cells, i: [(x[0], {**x[1], 'fill': x[1].get('fill') or 'E4EEEC', 'bold': True}) if isinstance(x, tuple) else (x, DIVF) for x in cells] if i == 5 else cells
    # divider (copy of an existing divider slide, so the look matches)
    src = pres.slides[2]; sl = dk.slide(); dk.n += 0
    cs = sl._element.cSld
    if src._element.cSld.find(qn('p:bg')) is not None: cs.insert(0, copy.deepcopy(src._element.cSld.find(qn('p:bg'))))
    for el in list(sl.shapes._spTree):
        if el.tag.endswith('}sp') or el.tag.endswith('}pic'): sl.shapes._spTree.remove(el)
    for el in src.shapes._spTree:
        if el.tag.endswith('}sp'): sl.shapes._spTree.append(copy.deepcopy(el))
    t = [sh for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
    def st(sh, s):
        r = sh.text_frame.paragraphs[0].runs; r[0].text = s
        for x in r[1:]: x.text = ''
    st(t[0], '6'); st(t[1], f'{CAMP} pre-campaign readiness'); st(t[2], f'{where}: NEAP readiness, trainings and micro plan quality')
    # 1 readiness
    sl = dk.slide(); header(dk, sl, f'{CAMP} readiness: {where}', 'Share of UCs meeting each NEAP readiness requirement' + (', by district' if area == 'ALL' else ''), None, source=f'Source: NEAP readiness, {CAMP}. Each figure is the average over UCs. Green meets the benchmark (100%; 80% for local, government accountable and female teams), red does not.')
    rows = []
    for k, lab, grp, b in RIND:
        i = K.index(k); r = [(lab, {'size': 10.5})]
        for j in IDX:
            v = rd[j]['v'][i]; r.append((pc(v, 0) if v is not None else '–', tone(v, b - 1e-9) if v is not None else {}))
        r.insert(1, (f'{b*100:.0f}%', {'fill': C['mint'], 'color': 'teal', 'bold': True}))
        rows.append([(grp, {'color': 'teal', 'bold': True, 'size': 9.5, 'fill': C['mint']})] + r)
    nc = len(IDX); tw = 8.6 if area == 'ALL' else 8.1
    table(sl, 0.5, 1.28, tw, ['Group', 'Requirement', 'Benchmark'] + L, rows, [1.2, 2.75, 1.05] + ([0.75] * nc if area == 'ALL' else [1.1] * nc), row_h=0.375, head_h=0.4, size=10.5, head_size=10, zebra=False, align=['l', 'l'] + ['c'] * (nc + 1), first_bold=True)
    v = lambda k: rd[ref]['v'][K.index(k)]
    low = [(lab, rd[ref]['v'][K.index(k)], b) for k, lab, g, b in RIND if rd[ref]['v'][K.index(k)] is not None and rd[ref]['v'][K.index(k)] < b - 1e-9]
    low.sort(key=lambda x: x[1])
    side = [f'{where}: {len(rd[ref]["v"]) - len(low)} of {len(RIND)} readiness requirements meet the benchmark, {rd[ref]["ucs"]} UCs reported.' if False else f'{where}: {len(RIND) - len(low)} of {len(RIND)} readiness requirements meet the benchmark ({rd[ref]["ucs"]} UCs reported).']
    if low: side.append('Below benchmark: ' + '; '.join(f'{lab.lower()} {pc(vv,0)}' for lab, vv, b in low[:6]) + ('.' if len(low) <= 6 else f' and {len(low)-6} more.'))
    else: side.append('Every requirement meets its benchmark.')
    callout(sl, 8.8 if area != 'ALL' else 9.3, 1.28, (4.05 if area != 'ALL' else 3.55), 5.0, [[(t_, {'size': 12})] for t_ in side], 'What needs attention', 'fail', size=12)
    # 2 AIC
    ta = aic[5]; gA = lambda i: ac[i]['g'] / ac[i]['aic'] if ac[i]['aic'] else None; fA = lambda i: ac[i]['f'] / ac[i]['aic'] if ac[i]['aic'] else None
    A0 = aic[ref]; rat = lambda A: A['a'] / A['e'] if A['e'] else None
    sl = dk.slide(); header(dk, sl, f'{CAMP}: AIC and UCMO trainings, {where}', 'Monitored training sessions, attendance and composition of area in-charges', None, source=f'Source: AIC/UCMO training monitoring and NEAP, {CAMP}. Attendance benchmark 90%; government accountable and female AICs benchmark 80%. Figures cover sessions monitored so far.')
    r0 = rat(A0)
    ks = [(nf(A0['sess']), 'Sessions monitored', f"{nf(A0['ucs'])} UCs covered", None), (pc(r0, 0), 'Attendance', f"{nf(A0['a'])} of {nf(A0['e'])} expected", ('pass' if r0 >= .9 else 'fail') if r0 is not None else None), (pc(A0['f'] / A0['a'], 0) if A0['a'] else '–', 'Female participants', 'of those attending', None), (pc(gA(ref), 0), 'Government accountable AICs', 'benchmark 80%', ('pass' if gA(ref) >= .8 else 'fail') if gA(ref) is not None else None), (pc(fA(ref), 0), 'Female AICs', 'benchmark 80%', ('pass' if fA(ref) >= .8 else 'fail') if fA(ref) is not None else None)]
    for i, (vv, l, sb, tn) in enumerate(ks): kpi(sl, 0.5 + i * 2.5, 1.28, 2.35, 1.2, vv, l, sb, tone=tn)
    rows = [[BF('Benchmark'), BF(''), BF(''), BF(''), BF(''), BF('90% or more'), BF(''), BF('80% or more'), BF('80% or more')]]
    for i in IDX:
        A = aic[i]; ra = rat(A)
        rows.append(dv([NN[i], nf(A['ucs']), nf(A['sess']), nf(A['e']), nf(A['a']), (pc(ra, 0), tone(ra, .9, .8)) if ra is not None else '–', pc(A['f'] / A['a'], 0) if A['a'] else '–', (pc(gA(i), 0), tone(gA(i), .8, .6)), (pc(fA(i), 0), tone(fA(i), .8, .6))], i))
    table(sl, 0.5, 2.65, 8.5, ['District', 'UCs covered', 'Sessions', 'Expected', 'Attended', 'Attendance', 'Female participants', 'Govt accountable AICs', 'Female AICs'], rows, [1.2, 0.8, 0.8, 0.85, 0.85, 0.95, 0.95, 1.1, 0.9], row_h=0.34, head_h=0.55, size=10.5, head_size=9, zebra=False)
    card(sl, 9.2, 2.65, 3.65, 2.95); card_title(sl, 9.2, 2.65, 3.65, 'AIC and UCMO training attendance', 'Benchmark 90%')
    bar_chart(sl, 9.25, 3.3, 3.55, 2.25, L, [('Attendance', [rat(aic[i]) or 0 for i in IDX])], [C['teal2']], fmt='0%', vmin=0.5, vmax=1.0, major=0.25, legend=False, lsize=9, gap=40, font=10)
    callout(sl, 0.5, 5.8, 12.35, 0.8, [[(f'{where}: AIC/UCMO training attendance is {pc(r0,0)} ({"below" if r0 is not None and r0 < .9 else "at or above"} the 90% benchmark). Government accountable AICs are {pc(gA(ref),0)} and female AICs {pc(fA(ref),0)} of {nf(ac[ref]["aic"])} AICs (benchmark 80%).' if r0 is not None else f'{where}: no AIC/UCMO training sessions monitored yet.', {'size': 12})]], 'Key message')
    # 3 team trainings
    tt_l = [ttd[x] if x in ttd else {} for x in [D[i] if i < 5 else 'DIVISION' for i in range(6)]]
    gT = lambda i: rd[i]['v'][K.index('govt')]; fT = lambda i: rd[i]['v'][K.index('female')]; tr_ = lambda i: rd[i]['v'][K.index('team')]
    rt = lambda T: T['pa'] / T['exp'] if T.get('exp') else None
    T0 = tt_l[ref]; q0 = rt(T0)
    sl = dk.slide(); header(dk, sl, f'{CAMP}: team trainings, {where}', 'Monitored team training sessions, attendance and composition of mobile teams', None, source=f'Source: team training monitoring and NEAP readiness, {CAMP}. Attendance benchmark 90%; government accountable and female teams benchmark 80%. Orakzai team training has not been monitored yet.')
    ks = [(nf(T0.get('s')), 'Sessions monitored', f"{nf(T0.get('uc'))} UCs covered", None), (pc(q0, 0), 'Attendance', f"{nf(T0.get('pa'))} of {nf(T0.get('exp'))} expected", ('pass' if q0 >= .9 else 'fail') if q0 is not None else None), (pc(T0['fe'] / T0['pa'], 0) if T0.get('pa') else '–', 'Female participants', 'of those attending', None), (pc(gT(ref), 0), 'Teams with govt member', 'benchmark 80%', ('pass' if gT(ref) >= .8 else 'fail') if gT(ref) is not None else None), (pc(fT(ref), 0), 'Teams with a female member', 'benchmark 80%', ('pass' if fT(ref) >= .8 else 'fail') if fT(ref) is not None else None)]
    for i, (vv, l, sb, tn) in enumerate(ks): kpi(sl, 0.5 + i * 2.5, 1.28, 2.35, 1.2, vv, l, sb, tone=tn)
    rows = [[BF('Benchmark'), BF(''), BF(''), BF(''), BF(''), BF('90% or more'), BF(''), BF('100%'), BF('80% or more'), BF('80% or more')]]
    for i in IDX:
        T = tt_l[i]; r_ = rt(T)
        rows.append(dv([NN[i], nf(T.get('uc')), nf(T.get('s')), nf(T.get('exp')), nf(T.get('pa')), (pc(r_, 0), tone(r_, .9, .8)) if r_ is not None else '–', pc(T['fe'] / T['pa'], 0) if T.get('pa') else '–', (pc(tr_(i), 0), tone(tr_(i), 1 - 1e-9, .8)), (pc(gT(i), 0), tone(gT(i), .8, .6)), (pc(fT(i), 0), tone(fT(i), .8, .6))], i))
    table(sl, 0.5, 2.65, 8.9, ['District', 'UCs covered', 'Sessions', 'Expected', 'Attended', 'Attendance', 'Female participants', 'Teams trained (NEAP)', 'Teams with govt member', 'Teams with female member'], rows, [1.1, 0.75, 0.75, 0.8, 0.8, 0.9, 0.9, 0.95, 1.0, 1.0], row_h=0.34, head_h=0.55, size=10.5, head_size=9, zebra=False)
    card(sl, 9.55, 2.65, 3.3, 2.95); card_title(sl, 9.55, 2.65, 3.3, 'Team training attendance', 'Benchmark 90%')
    bar_chart(sl, 9.6, 3.3, 3.2, 2.25, L, [('Attendance', [rt(tt_l[i]) or 0 for i in IDX])], [C['gold']], fmt='0%', vmin=0.5, vmax=1.0, major=0.25, legend=False, lsize=9, gap=40, font=10)
    callout(sl, 0.5, 5.8, 12.35, 0.8, [[(f'{where}: team training attendance is {pc(q0,0)}. Teams trained (NEAP) {pc(tr_(ref),0)}; teams with a government accountable member {pc(gT(ref),0)} and with a female member {pc(fT(ref),0)}, against an 80% benchmark.' if q0 is not None else f'{where}: no team training sessions monitored yet. Teams trained (NEAP) {pc(tr_(ref),0)}.', {'size': 12})]], 'Key message')
    # 4 MPQA
    mr = d['mpqR']; MP = [L1, L2, d['CAMP']]; MPS = [S1, S2, CS]
    sl = dk.slide(); header(dk, sl, f'MPQA: {where}', f'Last two campaigns compared with {CAMP}: UCs passed, intermediate and failed', None, source=f'Source: MPQA, {S1}, {S2} and {CAMP}. Pass = micro plan score 90 or more; intermediate 70 to 89; fail below 70. Benchmark: every UC assessed passes. Desk review and field validation scores are averages over UCs assessed.')
    for k, (r, sn, x0) in enumerate(zip(MP, MPS, (0.5, 4.65, 8.8))):
        w_ = 4.05 if k == 2 else 4.0; z = mr[r]; zz = z[ref]
        card(sl, x0, 1.28, w_, 2.8); card_title(sl, x0, 1.28, w_, f'MPQA result, {sn}', f'{zz["n_uc"]} UCs assessed: {zz["pass"]} pass, {zz["int"]} intermediate, {zz["fail"]} fail')
        LM = [i for i in IDX if i < 5] if area == 'ALL' else [ref]
        bar_chart(sl, x0 + 0.05, 1.95, w_ - 0.1, 2.1, [NN[i] for i in LM], [('Pass', [z[i]['pass'] for i in LM]), ('Intermediate', [z[i]['int'] for i in LM]), ('Fail', [z[i]['fail'] for i in LM])], [C['pass_'], C['watch'], C['fail']], stacked=True, fmt='0;;', lsize=9, gap=35, font=9)
    rows = [[BF('Benchmark'), BF('All pass'), BF('90 or more'), BF('90 or more'), BF('90 or more')]]
    for s_, r in zip(MPS, MP):
        a = mr[r][ref]
        rows.append([s_, f"{a['n_uc']} ({a['pass']} / {a['int']} / {a['fail']})"] + ([(f"{a['mp']:.1f}", tone(a['mp'], 90, 80)), (f"{a['ds']:.1f}", tone(a['ds'], 90, 80)), (f"{a['fv']:.1f}", tone(a['fv'], 90, 80))] if a['n_uc'] else ['–', '–', '–']))
    table(sl, 0.5, 4.3, 8.0, [where, 'UCs assessed (pass / int / fail)', 'Micro plan score', 'Desk review score', 'Field validation score'], rows, [1.3, 2.2, 1.5, 1.5, 1.6], row_h=0.36, head_h=0.5, size=10.5, head_size=9.5, zebra=False)
    lowall = d['mpqLowR'][CAMP]; low = lowall if area == 'ALL' else [x for x in lowall if x['d'] == area.upper()]
    lowtxt = ', '.join(f"{x['u'].title()} ({x['d'].title()}, {x['mp']:.1f})" for x in sorted(low, key=lambda x: x['mp'])) if low else 'none'
    zr = mr[CAMP][ref]
    callout(sl, 8.7, 4.3, 4.15, 2.3, [[(f'{CS}, {where}: {zr["pass"]} of {zr["n_uc"]} UCs assessed so far passed. Below 90: {lowtxt}.', {'size': 12})]], 'UCs to improve', 'gold', size=12)
    # 5 MPQA issues
    low = sorted(low, key=lambda x: x['mp']); lab = d['mpqi']
    sl = dk.slide()
    if not low:
        header(dk, sl, f'{CAMP} MPQA issues: {where}', 'No UC scored below 90', None, source=f'Source: MPQA, {CAMP}.')
        callout(sl, 0.5, 1.4, 12.35, 1.2, [[(f'Every UC assessed so far in {where} passed the micro plan quality assessment (score 90 or more).', {'size': 14})]], 'Key message', 'pass', size=13)
        return dk.n
    cnt = []
    for k, it in enumerate(lab):
        vals = [x['s'][k] for x in low if x.get('s') and x['s'][k] is not None]
        cnt.append((it['l'], it['g'], sum(1 for v_ in vals if v_ < 100), len(vals), (sum(vals) / len(vals)) if vals else None))
    cnt = sorted([c for c in cnt if c[2] > 0], key=lambda c: (-c[2], c[4]))
    header(dk, sl, f'{CAMP} MPQA issues: {where}', f'{len(low)} UCs scored below 90; number of these UCs with a shortfall on each check', None, source=f'Source: MPQA, {CAMP}. A shortfall is a score below 100 on that check. Desk = micro plan desk review; Field = field validation. Only checks with at least one shortfall are shown.')
    card(sl, 0.5, 1.28, 8.0, 5.3); card_title(sl, 0.5, 1.28, 8.0, 'Issues found in intermediate and failed UCs', f'Number of the {len(low)} UCs with a shortfall (teal = desk review, gold = field validation)')
    ch = bar_chart(sl, 0.55, 1.9, 7.9, 4.65, [c[0] for c in cnt], [('UCs with a shortfall', [c[2] for c in cnt])], [C['teal2']], kind='bar', fmt='0', vmin=0, vmax=len(low), major=1, legend=False, lsize=10, gap=35, font=10)
    point_colors(ch, 0, [C['teal2'] if c[1] == 'Desk' else C['gold'] for c in cnt])
    rows = [[x['u'].title(), x['d'].title(), (f"{x['mp']:.1f}", tone(x['mp'], 90, 70)), f"{x['ds']:.0f}", (f"{x['fv']:.0f}", tone(x['fv'], 90, 80))] for x in low]
    table(sl, 8.7, 1.28, 4.15, ['UC', 'District', 'Score', 'Desk', 'Field'], rows, [1.4, 0.8, 0.65, 0.6, 0.6], row_h=0.34, head_h=0.38, size=10, head_size=9.5, align=['l', 'l', 'c', 'c', 'c'], zebra=False)
    ds_, fv_ = sum(x['ds'] for x in low) / len(low), sum(x['fv'] for x in low) / len(low)
    cy = 1.28 + 0.38 + 0.34 * len(low) + 0.2
    callout(sl, 8.7, cy, 4.15, max(1.3, 6.58 - cy), [[(f"Most common: {cnt[0][0].lower()} ({cnt[0][2]} of {len(low)} UCs)" + (f"; {cnt[1][0].lower()} ({cnt[1][2]})" if len(cnt) > 1 else '') + '.', {'size': 12})], [((f"Field validation is the weaker part: average field score {fv_:.0f} against desk review {ds_:.0f}." if fv_ < ds_ else f"Desk review is the weaker part: average desk score {ds_:.0f} against field validation {fv_:.0f}."), {'size': 12})]], 'Reasons in brief', 'gold', size=12)
    return dk.n
