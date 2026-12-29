"""2026 Year Summary decks (Division + 5 districts): all complete 2026 campaigns (NID Apr, SNID May, SNID Sep, SNID Nov, NID Dec); NID Feb only has market survey data.
Usage (repo root): python3 tools/dtf/year.py [--write] [AREA ...]   -> decks/<AREA>_year_2026.pptx.txt
Starts from decks/<AREA>_pcr_dec.pptx.txt (cover, polio update slides), everything else is built from index.html DATA."""
import sys, os, io, re, json, copy, base64
sys.path.insert(0, os.path.dirname(__file__))
from lib import *
from pcrlib import ttl, reorder, renumber
from pptx import Presentation
from pptx.oxml.ns import qn
import pcrc_dec as X
from pcrc_dec import DATA, DS, units, UC, ICM, sel, sm, pc, nf, div, TOT, LOW
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.abspath(os.path.join(HERE, '..', '..'))
CAMPS = ['NID Apr 2026', 'SNID May 2026', 'SNID Sep 2026', 'SNID Nov 2026', 'NID Dec 2026']
SH = [c.replace(' 2026', '') for c in CAMPS]
COL = ['9AA7A4', '13716A', 'E3A72F', '6B4FA3', '2F6DB5', 'C0392B']

def build(area):
    base = os.path.join(ROOT, 'decks', f'{area}_pcr_dec.pptx.txt')
    p = Presentation(io.BytesIO(base64.b64decode(open(base).read())))
    S = list(p.slides); T = [ttl(s) for s in S]
    i0 = next(i for i, t in enumerate(T) if t.startswith('#Polio update'))
    i1 = next(i for i in range(i0 + 1, len(T)) if T[i].startswith('#'))
    keep = [S[0]] + [S[i] for i in range(i0, i1) if not T[i].startswith('Operational profile')]
    divsrc = S[i0]
    where = 'Kohat Division' if area == 'ALL' else area.title()
    footer = f'{where} · 2026 Year Summary'
    lay = [l for l in p.slide_layouts if l.name == 'Blank'][0]
    dk = Deck.__new__(Deck); dk.p = p; dk.blank = lay; dk.footer = footer; dk.n = 0
    U = units(area); labs = [u[0] for u in U]; tot_i = len(U) - 1
    unit_word = 'district' if area == 'ALL' else 'tehsil'
    ucs = {c: UC(area, c) for c in CAMPS}; icms = {c: ICM(area, c) for c in CAMPS}
    def new(title, sub=None, source=None):
        sl = dk.slide(); header(dk, sl, title, sub, None, source=source); return sl
    def divider(num, title, desc):
        sl = dk.slide(); cs = sl._element.cSld
        if divsrc._element.cSld.find(qn('p:bg')) is not None: cs.insert(0, copy.deepcopy(divsrc._element.cSld.find(qn('p:bg'))))
        for el in list(sl.shapes._spTree):
            if el.tag.endswith('}sp') or el.tag.endswith('}pic'): sl.shapes._spTree.remove(el)
        for el in divsrc.shapes._spTree:
            if el.tag.endswith('}sp'): sl.shapes._spTree.append(copy.deepcopy(el))
        t = [sh for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
        for sh, s in zip(t, (str(num), title, desc)):
            r = sh.text_frame.paragraphs[0].runs; r[0].text = s
            for x in r[1:]: x.text = ''
        return sl
    def agg(c, f=lambda x: True):
        u = sel(ucs[c], f); i = sel(icms[c], f)
        tg, cv, rm, sdc, st, lo = (sm(u, k) for k in ('tg', 'cv', 'rm', 'sdc', 'sm', 'lo'))
        return dict(n=len(u), tg=tg, cv=cv, cov=div(cv, tg), rm=rm, sdc=sdc, sdp=div(sdc, rm), st=st, lo=lo, stp=div(st, tg),
                    na=sm(u, 'stna'), rf=sm(u, 'stref'), rec=div(sm(i, 'vac'), sm(i, 'seen')), fm=div(sm(i, 'fm'), sm(i, 'ts')), pa=sm(i, 'pa'), ma=sm(i, 'ma'), ff=sm(i, 'ff'), nt=sm(i, 'nt'), tv=sm(i, 'tv'))
    A = {(c, k): agg(c, U[k][1]) for c in CAMPS for k in range(len(U))}
    camp_has = {c: A[(c, tot_i)]['n'] > 0 for c in CAMPS}
    # ---------------- 2026 overview
    divider(1, 'Campaigns of 2026', f'{where}: coverage, missed children and quality indicators across the five complete 2026 campaigns')
    sl = new('2026 campaigns at a glance', f'{where} · NID Apr, SNID May, SNID Sep, SNID Nov and NID Dec', 'Coverage includes catch-up, leftover and unrecorded coverage. Benchmarks: coverage 95%, same-day missed coverage 40%, still missed at most 0.75% of target, ICM recall 90%.')
    prof = [x for x in DATA['prof'] if True]
    rows = []
    for c, sn in zip(CAMPS, SH):
        a = A[(c, tot_i)]
        if not a['n']: rows.append([sn] + ['–'] * 9); continue
        lq = [x for x in X.pcr3.json.load(open(os.path.join(HERE, 'lqas_uc.json'))).get(c, []) if area == 'ALL' or x['d'] == area]
        lqp = div(sum(1 for x in lq if x['lq'] == 'Pass'), len(lq))
        rows.append([sn, nf(a['tg']), nf(a['cv']), (pc(a['cov'], 1), tone(a['cov'], .95, .9)), (pc(a['sdp']), tone(a['sdp'], .4, .3)), nf(a['st']), (pc(a['stp'], 2), tone(a['stp'], .0075, None, False)),
                     (pc(a['rec'], 1), tone(a['rec'], .9, .85)), (pc(lqp), tone(lqp, 1.0, .8)) if lqp is not None else '–', f'{a["pa"]}'])
    table(sl, 0.45, 1.3, 12.4, ['Campaign', 'Target', 'Covered', 'Coverage %', 'Same-day missed %', 'Still missed', 'Still missed % of target', 'ICM recall %', 'LQAS lots passed', 'Poorly covered areas (ICM)'],
          rows, [1.3, 1.2, 1.2, 1.1, 1.3, 1.1, 1.4, 1.1, 1.2, 1.5], row_h=0.6, head_h=0.7, size=12.5, head_size=10, zebra=True, align=['l'] + ['c'] * 9, floor=9)
    ok = [c for c in CAMPS if camp_has[c] and (A[(c, tot_i)]['cov'] or 0) >= .95]
    best = max((c for c in CAMPS if camp_has[c]), key=lambda c: A[(c, tot_i)]['cov'] or 0); worst = min((c for c in CAMPS if camp_has[c]), key=lambda c: A[(c, tot_i)]['cov'] or 0)
    callout(sl, 0.45, 5.2, 12.4, 1.3, [[(f'{where}: coverage was 95% or more in {len(ok)} of {sum(camp_has.values())} campaigns. Highest: {best.replace(" 2026","")} ({pc(A[(best, tot_i)]["cov"], 1)}); lowest: {worst.replace(" 2026","")} ({pc(A[(worst, tot_i)]["cov"], 1)}). Same-day missed coverage ranged from {pc(min(A[(c, tot_i)]["sdp"] for c in CAMPS if camp_has[c]))} to {pc(max(A[(c, tot_i)]["sdp"] for c in CAMPS if camp_has[c]))}.', {'size': 13})]], 'Key message')
    # ---------------- coverage trend
    def trend(title, key, bm, fmt_p, sub, lab, vmin, vmax, note, good_hi=True):
        sl = new(title, f'{where} · {sub}', note)
        ser = [(labs[k], [A[(c, k)][key] or 0 for c in CAMPS]) for k in range(len(U))]
        bar_chart(sl, 0.45, 1.25, 7.0, 5.2, SH, ser, COL[:len(U)], kind='col', fmt='0%', vmin=vmin, vmax=vmax, lsize=8, font=10, gap=40, overlap=-5)
        rows = []
        for k, l in enumerate(labs):
            r = [(l, {'bold': True} | (TOT if k == tot_i else {}))]
            for c in CAMPS:
                v = A[(c, k)][key]
                r.append((pc(v, fmt_p), tone(v, bm[0], bm[1], good_hi)) if v is not None else '–')
            rows.append(r)
        table(sl, 7.7, 1.3, 5.2, [lab] + SH, rows, [1.7] + [3.5 / 5] * 5, row_h=0.5, head_h=0.45, size=11, head_size=10, align=['l'] + ['c'] * 5, floor=9)
        return sl
    divider(2, 'Coverage and missed children', f'{where}: coverage, same-day missed coverage and still missed by {unit_word} and campaign')
    trend('Coverage by campaign', 'cov', (.95, .9), 0, f'by {unit_word}, benchmark 95%', unit_word.title(), 0.8, 1.05, 'Coverage = children covered (including catch-up, leftover and unrecorded) / target.')
    trend('Same-day missed coverage by campaign', 'sdp', (.4, .3), 0, f'by {unit_word}, benchmark 40%', unit_word.title(), 0, 0.8, 'Same-day missed coverage = recorded missed children covered the same day / recorded missed.')
    trend('Still missed (of target) by campaign', 'stp', (.0075, None), 2, f'by {unit_word}, benchmark 0.75% or less', unit_word.title(), 0, None, 'Still missed = children still missed after catch-up, as a share of the target.', False)
    sl = new('Still missed children: NA and refusals', f'{where} · children still missed after catch-up, by campaign', 'NA = not available (child away or house locked); refusals = refusals still not vaccinated. LO = leftover areas not reached.')
    rows = []
    for c, sn in zip(CAMPS, SH):
        a = A[(c, tot_i)]
        rows.append([sn] + ([nf(a['st']), nf(a['na']), nf(a['rf']), pc(div(a['rf'], a['st'])), nf(a['lo'])] if camp_has[c] else ['–'] * 5))
    table(sl, 0.45, 1.3, 12.4, ['Campaign', 'Still missed', 'Still NA', 'Still refusals', 'Refusals share of still missed', 'Still leftover (LO)'], rows, [1.6, 1.6, 1.6, 1.6, 2.2, 1.8], row_h=0.6, head_h=0.6, size=13, head_size=10.5, align=['l'] + ['c'] * 5, floor=9)
    # ---------------- quality indicators
    divider(3, 'Quality indicators', f'{where}: ICM, LQAS, market survey, MPQA and readiness across 2026')
    trend('ICM recall by campaign', 'rec', (.9, .85), 1, f'by {unit_word}, benchmark 90%', unit_word.title(), 0.7, 1.0, 'Recall = children vaccinated / children checked on recall in ICM clusters.')
    sl = new('ICM findings by campaign', f'{where} · poorly covered areas, missed areas, NT and TVBMC children', 'Source: ICM household clusters. NT = children in non-trusted houses; TVBMC = team vaccinated but missed child; FFM = fake finger marking.')
    rows = []
    for lab, key in (('Poorly covered areas', 'pa'), ('Missed areas', 'ma'), ('Children in NT houses', 'nt'), ('TVBMC children', 'tv'), ('FFM (fake finger marking)', 'ff')):
        rows.append([lab] + [nf(A[(c, tot_i)][key]) if camp_has[c] else '–' for c in CAMPS])
    rows.insert(0, ['Recall %'] + [(pc(A[(c, tot_i)]['rec'], 1), tone(A[(c, tot_i)]['rec'], .9, .85)) if camp_has[c] else '–' for c in CAMPS])
    rows.insert(1, ['FM seen %'] + [(pc(A[(c, tot_i)]['fm'], 1), tone(A[(c, tot_i)]['fm'], .95, .9)) if camp_has[c] else '–' for c in CAMPS])
    table(sl, 0.45, 1.3, 12.4, ['Indicator'] + SH, rows, [3.4] + [1.8] * 5, row_h=0.6, head_h=0.5, size=13, head_size=11, align=['l'] + ['c'] * 5, floor=9)
    # LQAS + market survey
    lq = X.pcr3.json.load(open(os.path.join(HERE, 'lqas_uc.json')))
    sl = new('LQAS by campaign', f'{where} · lots sampled and passed, by {unit_word}', 'Source: LQAS, one lot per sampled UC. Benchmark: every lot passes. – = no lots sampled.')
    hdr = [unit_word.title()] + [f'{s}\nLots passed' for s in SH]; rows = []
    for k, (l, f) in enumerate(U):
        r = [(l, {'bold': True} | (TOT if k == tot_i else {}))]
        for c in CAMPS:
            rr = [x for x in lq.get(c, []) if (area == 'ALL' or x['d'] == area) and f({'d': x['d'], 't': x['t']})]
            if not rr: r.append('–'); continue
            ps = sum(1 for x in rr if x['lq'] == 'Pass'); v = ps / len(rr)
            r.append((f'{ps} of {len(rr)} ({v*100:.0f}%)', tone(v, 1.0, .8)))
        rows.append(r)
    table(sl, 0.45, 1.3, 12.4, hdr, rows, [1.8] + [2.1] * 5, row_h=0.55, head_h=0.6, size=11.5, head_size=10, align=['l'] + ['c'] * 5, floor=9)
    MSC = ['NID Feb 2026'] + CAMPS
    sl = new('Market survey across 2026', f'{where} · children checked without a finger mark, by campaign', 'Source: market survey. Working benchmark: 5% or less of children checked without a finger mark. NID Feb 2026 has market survey data only.')
    rows = []
    for c in MSC:
        ms = [x for x in DATA['ms'] if x['Campaign'] == c and (area == 'ALL' or x['District'] == area)]
        ck, mi = sm(ms, 'child_0_59_checked'), sm(ms, 'total_missed'); v = div(mi, ck)
        rows.append([c.replace(' 2026', ''), nf(len(ms)), nf(ck), nf(mi), (pc(v, 1), tone(v, .05, .1, False)) if v is not None else '–', nf(sm(ms, 'team_not_visited')), nf(sm(ms, 'team_missed_child')), nf(sm(ms, 'child_away')), nf(sm(ms, 'refusal')), nf(sm(ms, 'other'))])
    table(sl, 0.45, 1.3, 12.4, ['Campaign', 'Sites', 'Checked', 'No finger mark', 'No mark %', 'Team did not visit', 'Team missed child', 'Child away', 'Refusal', 'Other'], rows, [1.4] + [1.2] * 9, row_h=0.6, head_h=0.7, size=12, head_size=10, align=['l'] + ['c'] * 9, floor=9)
    # MPQA
    mq = {c: [x for x in DATA['mpq'] if x['r'] == c and (area == 'ALL' or x['d'] == area)] for c in CAMPS}
    sl = new('MPQA across 2026', f'{where} · UCs assessed and result', 'Source: MPQA. Pass = micro plan score 90 or more; intermediate 70 to 89; fail below 70. Benchmark: every UC assessed passes.')
    rows = []
    for c, sn in zip(CAMPS, SH):
        u = mq[c]
        if not u: rows.append([sn] + ['–'] * 5); continue
        ps = sum(1 for x in u if x['mp'] >= 90); fl = sum(1 for x in u if x['mp'] < 70); it = len(u) - ps - fl
        rows.append([sn, str(len(u)), str(ps), (str(it), LOW if it else {}), (str(fl), LOW if fl else {}), (pc(ps / len(u)), tone(ps / len(u), 1.0, .8))])
    table(sl, 0.45, 1.3, 12.4, ['Campaign', 'UCs assessed', 'Pass', 'Intermediate', 'Fail', 'Passed %'], rows, [2, 2, 2, 2, 2, 2], row_h=0.6, head_h=0.55, size=13, head_size=11, align=['l'] + ['c'] * 5, floor=9)
    # readiness
    sl = new('NEAP readiness across 2026', f'{where} · average of UC-level readiness by campaign', 'Green = benchmark achieved, red = below the benchmark (100%; 80% for local, government and female team members).')
    rows = []
    for k, lab, g, b in X.RIND:
        r = [g, lab, (f'{b*100:.0f}%', {'fill': 'DCE9F7', 'bold': True})]
        for c in CAMPS:
            v = X.rdy_mean(area, c, lambda x: True, k)
            r.append((f'{v:.1f}%', tone(v / 100, b - 1e-9)) if v is not None else '–')
        rows.append(r)
    table(sl, 0.45, 1.25, 12.4, ['Group', 'Indicator', 'Bench-\nmark'] + SH, rows, [1.6, 3.4, 0.8] + [1.3] * 5, row_h=0.36, head_h=0.5, size=10.5, head_size=9.5, align=['l', 'l', 'c'] + ['c'] * 5, first_bold=False, floor=9)
    # ---------------- recurring problems
    divider(4, 'Recurring problems', f'{where}: UCs that missed the benchmarks again and again in 2026')
    byuc = {}
    for c in CAMPS:
        for x in ucs[c]:
            e = byuc.setdefault((x['d'], x['t'], x['u']), {'c95': [], 'c40': [], 'st': 0})
            if x.get('tg') and x['cv'] / x['tg'] < .95: e['c95'].append(c)
            if x.get('rm') and (div(x.get('sdc'), x.get('rm')) or 0) < .4: e['c40'].append(c)
            e['st'] += x.get('sm') or 0
    def recur(key, title, note):
        rows = sorted([(k, e) for k, e in byuc.items() if len(e[key]) >= 3], key=lambda z: (-len(z[1][key]), -z[1]['st']))
        sl = new(title, f'{where} · UCs below the benchmark in at least 3 of the 5 complete campaigns · {len(rows)} UCs', note)
        if not rows: callout(sl, 0.45, 1.4, 12.4, 1.2, 'No UC was below this benchmark in 3 or more campaigns.', 'Result', 'pass'); return
        shown = rows[:16]
        tb = [[k[0].title(), k[1].title(), k[2], (f'{len(e[key])} of 5', LOW)] + [('Below', LOW) if c in e[key] else ('Met', {}) for c in CAMPS] for k, e in shown]
        table(sl, 0.45, 1.25, 12.4, ['District', 'Tehsil', 'UC', 'Times below'] + SH, tb, [1.4, 1.6, 2.2, 1.2] + [1.2] * 5, row_h=0.31, head_h=0.4, size=10.5, head_size=9.5, align=['l', 'l', 'l', 'c'] + ['c'] * 5, floor=9)
        if len(rows) > 16: text(sl, 0.45, 6.62, 12.4, 0.25, f'{len(rows) - 16} more UCs not shown.', 10, False, 'muted', italic=True)
    recur('c95', 'UCs repeatedly below 95% coverage', 'Coverage includes catch-up, leftover and unrecorded coverage. Benchmark 95%.')
    recur('c40', 'UCs repeatedly below 40% same-day missed coverage', 'Benchmark: at least 40% of recorded missed children covered the same day.')
    ic = {}
    for c in CAMPS:
        for x in icms[c]:
            if (x.get('pa') or 0) > 0 or (x.get('ma') or 0) > 0: pass
    pa = X.pcr3.json.load(open(os.path.join(HERE, 'icm_uc.json')))
    ru = {}
    for c in CAMPS:
        for x in pa.get(c, []):
            if (area == 'ALL' or x['d'] == area) and x['pa'] > 0: ru.setdefault((x['d'], x['t'], x['u']), {})[c] = x['pa']
    rows = sorted([(k, v) for k, v in ru.items() if len(v) >= 3], key=lambda z: (-len(z[1]), -sum(z[1].values())))
    sl = new('UCs repeatedly with ICM poorly covered areas', f'{where} · UCs with poorly covered areas in at least 3 of the 5 campaigns · {len(rows)} UCs', 'Source: ICM data. Number = poorly covered areas found in the UC; – = none found.')
    if not rows: callout(sl, 0.45, 1.4, 12.4, 1.2, 'No UC had poorly covered areas in 3 or more campaigns.', 'Result', 'pass')
    else:
        tb = [[k[0].title(), k[1].title(), k[2].title(), (f'{len(v)} of 5', LOW)] + [str(v[c]) if c in v else '–' for c in CAMPS] for k, v in rows[:16]]
        table(sl, 0.45, 1.25, 12.4, ['District', 'Tehsil', 'UC', 'Times'] + SH, tb, [1.4, 1.6, 2.2, 1.2] + [1.2] * 5, row_h=0.31, head_h=0.4, size=10.5, head_size=9.5, align=['l', 'l', 'l', 'c'] + ['c'] * 5, floor=9)
    # ---------------- key findings
    divider(5, 'Findings for 2026', f'{where}: summary of the year')
    sl = new('Key findings of 2026', where, 'Computed from the NID Apr, SNID May, SNID Sep, SNID Nov and NID Dec data of the dashboard.')
    have = [c for c in CAMPS if camp_has[c]]
    cov = [A[(c, tot_i)]['cov'] for c in have]; sdp = [A[(c, tot_i)]['sdp'] for c in have]; rc = [A[(c, tot_i)]['rec'] for c in have]
    low_u = min(range(len(U) - 1), key=lambda k: sum(A[(c, k)]['cov'] or 0 for c in have if A[(c, k)]['n']) / max(1, sum(1 for c in have if A[(c, k)]['n'])))
    low_sd = min(range(len(U) - 1), key=lambda k: sum(A[(c, k)]['sdp'] or 0 for c in have if A[(c, k)]['n']) / max(1, sum(1 for c in have if A[(c, k)]['n'])))
    n95 = len([1 for k, e in byuc.items() if len(e['c95']) >= 3]); n40 = len([1 for k, e in byuc.items() if len(e['c40']) >= 3])
    pts = [f'Coverage: {pc(min(cov), 1)} to {pc(max(cov), 1)} across the campaigns; the benchmark of 95% was met in {len([v for v in cov if v >= .95])} of {len(cov)}. Lowest average coverage: {labs[low_u]}.',
           f'Same-day missed coverage stayed between {pc(min(sdp))} and {pc(max(sdp))} against a 40% benchmark. Lowest average: {labs[low_sd]}.',
           f'ICM recall ranged from {pc(min(rc), 1)} to {pc(max(rc), 1)} (benchmark 90%).',
           f'{n95} UCs were below 95% coverage and {n40} UCs below 40% same-day missed coverage in at least 3 of the 5 campaigns: these need a standing plan, not a campaign-by-campaign fix.',
           'NID Feb 2026 has market survey data only; coverage, ICM, LQAS, MPQA and readiness of that campaign are not in the dashboard.']
    callout(sl, 0.6, 1.3, 12.1, 4.8, [[('•  ' + t_, {'size': 14})] for t_ in pts], 'Summary', 'gold', size=14)
    # ---------------- contents
    cs = new('Contents', f'{where} · 2026 Year Summary')
    items = [('1', 'Campaigns of 2026', 'Overview of the five complete campaigns'), ('2', 'Coverage and missed children', 'Coverage, same-day missed coverage, still missed'),
             ('3', 'Quality indicators', 'ICM, LQAS, market survey, MPQA and readiness'), ('4', 'Recurring problems', 'UCs below benchmark in several campaigns'), ('5', 'Findings for 2026', 'Summary of the year')]
    pu = ('P', 'Polio update', 'Global and Pakistan update, polio cases and spot map')
    for k, (a, b, c_) in enumerate([pu] + items):
        y = 1.25 + k * 0.9
        r_ = rect(cs, 0.9, y, 0.62, 0.62, C['gold'], shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2); shape_text(r_, a if a != 'P' else '0', 20, True, 'teal')
        text(cs, 1.8, y - 0.02, 10.5, 0.4, b, 19, True, 'teal'); text(cs, 1.8, y + 0.34, 10.5, 0.35, c_, 12.5, False, 'muted')
    # cover
    for sh in S[0].shapes:
        if sh.has_text_frame:
            for para in sh.text_frame.paragraphs:
                for r in para.runs:
                    if 'NID Dec 2026' in r.text: r.text = r.text.replace('NID Dec 2026', '2026 Year Summary')
                    if r.text.startswith('POST CAMPAIGN'): r.text = 'YEAR SUMMARY REPORT'
                    if '·' in r.text and 'Polio update' in r.text: r.text = 'Polio update · Coverage · Quality indicators · Recurring problems · Findings'
    for s_ in keep[1:]:
        if ttl(s_).startswith('#Polio update'):
            t = [sh for sh in s_.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
            for sh, v in zip(t, ('0', 'Polio update', 'Global and Pakistan update, polio cases in the division and spot map')):
                r = sh.text_frame.paragraphs[0].runs; r[0].text = v
                for x in r[1:]: x.text = ''
    # order: cover, contents, polio (divider P?) , rest
    new_sl = list(p.slides)[len(S):]
    contents = new_sl[-1]; rest = new_sl[:-1]
    order = [S[0], contents] + [s for s in keep[1:]] + rest
    reorder(p, order)
    renumber(p)
    for s in p.slides:
        for sh in s.shapes:
            if sh.has_text_frame and sh.top > Inches(7):
                t = sh.text_frame.text.strip()
                if 'Post Campaign Review' in t: r = sh.text_frame.paragraphs[0].runs; r[0].text = footer; [setattr(x, 'text', '') for x in r[1:]]
    for s in list(p.slides)[-40:]:
        for sh in s.shapes:
            if sh.has_chart:
                cp = sh.chart.part; ed = cp._element.find(qn('c:externalData'))
                if ed is not None: rid = ed.get(qn('r:id')); cp._element.remove(ed); cp.drop_rel(rid)
    return p

if __name__ == '__main__':
    args = sys.argv[1:]; write = '--write' in args; args = [a for a in args if a != '--write']
    os.makedirs('/tmp/yr', exist_ok=True)
    for a in (args or ['ALL'] + DS):
        p = build(a); buf = io.BytesIO(); p.save(buf)
        if write: open(os.path.join(ROOT, 'decks', f'{a}_year_2026.pptx.txt'), 'w').write(base64.b64encode(buf.getvalue()).decode())
        open(f'/tmp/yr/{a}.pptx', 'wb').write(buf.getvalue()); print(a, len(p.slides), flush=True)
