"""Post Campaign Review deck for NID Dec 2026 (Division and the 5 districts).
Starts from decks/<AREA>_pcr_nov.pptx.txt: keeps the polio update / profile parts (1, 2) and the NID Dec readiness section (moved up as part 3),
drops the SNID Nov pre/intra/post-campaign and HRA parts, and appends new part 4 (intra-campaign: coverages, ICM), part 5 (post-campaign: LQAS, market survey). Data: index.html DATA (UC coverage incl. catch-up, leftover and unrecorded coverage; ICM; market survey).
Usage (repo root): python3 tools/dtf/pcr_dec.py [ALL HANGU KARAK KOHAT KURRAM ORAKZAI]  -> decks/<AREA>_pcr_dec.pptx.txt"""
import sys, os, io, re, json, copy, base64
sys.path.insert(0, os.path.dirname(__file__))
from lib import *
from pcrlib import ttl
from pptx import Presentation
from pptx.oxml.ns import qn
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.abspath(os.path.join(HERE, '..', '..'))
_s = open(os.path.join(ROOT, 'index.html'), encoding='utf8').read()
DATA = json.JSONDecoder().raw_decode(_s[_s.index('const DATA=') + 11:])[0]
DS = ['HANGU', 'KARAK', 'KOHAT', 'KURRAM', 'ORAKZAI']
R = 'NID Dec 2026'; RS = ['SNID Sep 2026', 'SNID Nov 2026', R]
DAYS = (1, 2, 3, 4)
pc = lambda v, p=0: '–' if v is None else f'{v*100:.{p}f}%'
nf = lambda v: '–' if v is None else f'{int(round(v)):,}'
div = lambda a, b: (a / b) if b else None
TOT = {'fill': 'E4EEEC', 'bold': True}
LOW = {'fill': C['fail_s'], 'color': C['fail'], 'bold': True}

def sm(rows, f): return sum((x.get(f) or 0) for x in rows)

def unitsof(area):
    """(labels, selector per unit, label of total)"""
    if area == 'ALL':
        return [d.title() for d in DS], [lambda x, d=d: x.get('d', x.get('District')) == d for d in DS], 'Division total'
    ts = sorted({x['t'] for x in DATA['uc'] if x['r'] == R and x['d'] == area})
    return ts, [lambda x, t=t: (x.get('t', x.get('Tehsil')) or '').upper() == t.upper() for t in ts], 'District total'

def build(area):
    base = os.path.join(ROOT, 'decks', f'{area}_pcr_nov.pptx.txt')
    p = Presentation(io.BytesIO(base64.b64decode(open(base).read())))
    S = list(p.slides); T = [ttl(s) for s in S]
    i_pre = next(i for i, t in enumerate(T) if t == '#Pre-campaign indicators')
    i_rdy = next(i for i, t in enumerate(T) if t.startswith('#NID Dec 2026 pre-campaign readiness'))
    drop = list(range(i_pre, i_rdy)) + [1]  # also the old contents slide (rebuilt)
    ids = p.slides._sldIdLst; sl_ids = list(ids)
    for i in sorted(drop, reverse=True):
        rid = sl_ids[i].get(qn('r:id')); p.part.drop_rel(rid); ids.remove(sl_ids[i])
    where = 'Kohat Division' if area == 'ALL' else area.title()
    footer = f'{where} · Post Campaign Review and Pre-Campaign Readiness · NID Dec 2026'
    lay = [l for l in p.slide_layouts if l.name == 'Blank'][0]
    dk = Deck.__new__(Deck); dk.p = p; dk.blank = lay; dk.footer = footer; dk.n = 0
    P = lambda rows, sel: [x for x in rows if sel(x)]
    labs, sels, totlab = unitsof(area)
    CL = labs + [totlab]; SELS = sels + [lambda x: True]
    uc = [x for x in DATA['uc'] if x['r'] == R and (area == 'ALL' or x['d'] == area)]
    def ucr(r, rows=None): return [x for x in (rows or DATA['uc']) if x['r'] == r and (area == 'ALL' or x['d'] == area)]
    def per(rows, f, c=None): return [f(P(rows, s)) for s in SELS]
    camp = 'NID Dec 2026'
    def new(title, sub=None, source=None):
        sl = dk.slide(); header(dk, sl, title, sub, None, source=source); return sl
    # ---- divider copy (look of existing divider = slide with number + title + description)
    divsrc = next(s for i, s in enumerate(p.slides) if ttl(s).startswith('#') and ttl(s) != '')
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
    # readiness divider: becomes part 3
    for s in p.slides:
        if ttl(s).startswith('#NID Dec 2026 pre-campaign readiness'):
            t = [sh for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
            r = t[0].text_frame.paragraphs[0].runs; r[0].text = '3'
            for x in r[1:]: x.text = ''
            r = t[1].text_frame.paragraphs[0].runs; r[0].text = 'Pre-campaign indicators'
            for x in r[1:]: x.text = ''
    # ---------------------------------------------------------------- PART 4: intra-campaign
    divider(4, 'Intra-campaign indicators', f'{where}: coverages, missed children and ICM, NID Dec 2026 (12 to 15 December, catch-up included)')
    # reach
    tg = per(uc, lambda r: sm(r, 'tg')); cv = per(uc, lambda r: sm(r, 'cv')); rm = per(uc, lambda r: sm(r, 'rm')); cm = per(uc, lambda r: sm(r, 'cm'))
    sdc = per(uc, lambda r: sm(r, 'sdc')); smx = per(uc, lambda r: sm(r, 'sm')); lo = per(uc, lambda r: sm(r, 'lo'))
    n = len(CL); wd = [2.6] + [1.15] * n
    def hdr(): return ['INDICATORS'] + [c.upper() for c in CL]
    def trow(lab, vals, f=nf, tf=None):
        return [(lab, {'bold': True})] + [(f(v), (tf(v) if tf else {}) | ({'fill': 'E4EEEC', 'bold': True} if i == n - 1 else {})) for i, v in enumerate(vals)]
    cov = [div(a, b) for a, b in zip(cv, tg)]; sdp = [div(a, b) for a, b in zip(sdc, rm)]
    sl = new('Campaign reach and same-day performance', f'{where} · {camp} · children covered include catch-up, leftover and unrecorded coverage',
             'Source: control room, catch-up, after catch-up and leftover coverage data. Coverage benchmark 95%; same-day missed coverage benchmark 40%.')
    rows = [trow('Target (under 5 years children)', tg), trow('Children covered', cv), trow('Coverage %', cov, pc, lambda v: tone(v, 0.95, 0.9)), trow('Recorded missed', rm),
            trow('Covered missed', cm), trow('Still missed', smx), trow('Same-day missed coverage %', sdp, pc, lambda v: tone(v, 0.5, 0.4))]
    table(sl, 0.5, 1.3, 12.3, hdr(), rows, wd, row_h=0.6, head_h=0.55, size=13, head_size=11, zebra=True, align=['l'] + ['c'] * n)
    # missed summary
    sl = new('Missed children summary', f'{where} · {camp}', 'Source: control room, catch-up, after catch-up and leftover data. LO = leftover (areas not reached during the campaign).')
    f = lambda k: per(uc, lambda r: sm(r, k))
    rows = [trow('NA recorded', f('rn')), trow('Refusals recorded', f('rr')), trow('Recorded missed', rm), trow('Covered missed', cm), trow('Still NA', f('stna')), trow('Still refusals', f('stref')),
            trow('Still missed', smx), trow('Leftover recorded', f('lor')), trow('LO covered', f('loc')), trow('Still leftover (LO)', lo),
            trow('Total still missed (still missed + still LO)', [a + b for a, b in zip(smx, lo)])]
    table(sl, 0.5, 1.25, 12.3, hdr(), rows, wd, row_h=0.43, head_h=0.5, size=12, head_size=11, zebra=True, align=['l'] + ['c'] * n)
    # stacked share
    sl = new('What happened to the children recorded as missed', f'{where} · {camp}', 'Share of recorded missed children covered the same day, covered later by revisits, or still missed.')
    a = [div(x, y) or 0 for x, y in zip(sdc, rm)]; c3 = [div(x, y) or 0 for x, y in zip(smx, rm)]; b = [max(0, 1 - u - v) for u, v in zip(a, c3)]
    bar_chart(sl, 0.7, 1.3, 11.9, 5.0, CL, [('Covered the same day', a), ('Covered later', b), ('Still missed', c3)], ['1F8A5B', '2F6DB5', 'C0392B'], kind='bar', stacked=True, fmt='0%', vmin=0, vmax=1, lsize=12, font=12, gap=45)
    # other coverages
    sl = new('Other coverages', f'{where} · {camp}', 'Children vaccinated through each strategy as recorded in the control room. Unrecorded coverage = children vaccinated who were not on the recorded missed list; it is included in total coverage.')
    g = lambda k: per(uc, lambda r: sm(r, k))
    rows = [trow('MMP coverage', g('mb')), trow('Guest coverage', g('gs')), trow('School coverage', g('sc')), trow('Fixed site coverage', g('fx'))] + ([trow('Transit site coverage', g('tr'))] if any(x.get('tr') is not None for x in uc) else []) + [trow('Unrecorded coverage', g('ucv'))]
    table(sl, 0.5, 1.3, 12.3, hdr(), rows, wd, row_h=0.62, head_h=0.55, size=13, head_size=11, zebra=True, align=['l'] + ['c'] * n)
    # coverage charts
    for ttl_, vals, bm, lab in (('Household coverage by ' + ('district' if area == 'ALL' else 'tehsil'), cov, 0.95, 'Coverage'), ('Same-day missed coverage by ' + ('district' if area == 'ALL' else 'tehsil'), sdp, 0.40, 'Same-day missed coverage')):
        sl = new(ttl_ + f', {camp}', f'{where} · benchmark {pc(bm)}', 'Coverage = children covered (including catch-up, leftover, unrecorded) / target. Same-day missed coverage = covered the same day / recorded missed.' if bm > .5 else 'Same-day missed coverage = missed children covered the same day / recorded missed children.')
        ch = bar_chart(sl, 0.7, 1.3, 11.9, 5.0, CL, [(lab, [v or 0 for v in vals])], ['13716A'], kind='col', fmt='0%', vmin=0, vmax=1.05 if bm > .5 else max(0.8, max((v or 0) for v in vals) + 0.15), lsize=12, font=12)
        point_colors(ch, 0, ['1F8A5B' if (v or 0) >= bm else 'C0392B' for v in vals])
    # UC lists
    def uclist(title, sub, sel, cols, hd, fmtr, source, key, cap=None):
        rows = sorted([x for x in uc if sel(x)], key=key); tot_n = len(rows)
        if cap and len(rows) > cap: rows = rows[:cap]; source += f' Top {cap} of {tot_n} UCs shown; the full list is on the dashboard.'
        if not rows:
            sl = new(title, sub, source); callout(sl, 0.5, 1.4, 12.3, 1.2, 'No UC fell below the benchmark.', 'Result', 'pass'); return
        PER = 15; pages = [rows[i:i + PER] for i in range(0, len(rows), PER)]
        for k, pg in enumerate(pages):
            sl = new(title + ('' if len(pages) == 1 else f' ({k+1} of {len(pages)})'), sub + f' · {tot_n} UCs', source)
            table(sl, 0.5, 1.25, 12.3, hd, [fmtr(x) for x in pg], cols, row_h=0.34, head_h=0.45, size=11.5, head_size=10.5, zebra=True, align=['l', 'l', 'l'] + ['c'] * (len(hd) - 3))
    sdu = lambda x: div(x.get('sdc'), x.get('rm'))
    uclist('UCs below 95% coverage', f'{where} · {camp}', lambda x: x.get('tg') and x['cv'] / x['tg'] < 0.95, [1.3, 1.6, 2.4, 1, 1, 1, 1.2],
           ['District', 'Tehsil', 'UC', 'Target', 'Covered', 'Coverage %', 'Still missed'], lambda x: [x['d'].title(), x['t'].title(), x['u'], nf(x['tg']), nf(x['cv']), (pc(x['cv'] / x['tg'], 1), LOW), nf(x.get('sm'))],
           'Source: UC coverage including catch-up, leftover and unrecorded coverage. Benchmark 95%.', lambda x: x['cv'] / x['tg'])
    uclist('UCs below 40% same-day missed coverage', f'{where} · {camp}', lambda x: x.get('rm') and (sdu(x) or 0) < 0.4, [1.3, 1.6, 2.4, 1.1, 1.1, 1.3, 1.2],
           ['District', 'Tehsil', 'UC', 'Recorded missed', 'Covered same day', 'Same-day %', 'Still missed'], lambda x: [x['d'].title(), x['t'].title(), x['u'], nf(x['rm']), nf(x['sdc']), (pc(sdu(x), 0), LOW), nf(x.get('sm'))],
           'Source: UC coverage data. Benchmark: at least 40% of recorded missed children covered the same day. UCs with no recorded missed children are not listed.', lambda x: sdu(x))
    # scorecard
    sl = new('Benchmark scorecard', f'{where} · {camp}', 'Benchmarks: coverage at least 95%; same-day missed coverage at least 40%; still missed at most 0.75% of target and at most 5% of recorded missed.')
    stt = [div(a, b) for a, b in zip(smx, tg)]; str_ = [div(a, b) for a, b in zip(smx, rm)]
    rows = []
    for i, c in enumerate(CL):
        ok = [cov[i] is not None and cov[i] >= .95, sdp[i] is not None and sdp[i] >= .4, stt[i] is not None and stt[i] <= .0075, str_[i] is not None and str_[i] <= .05]
        fx = (lambda t: t | ({'fill': 'E4EEEC'} if i == n - 1 else {}))
        rows.append([(c, {'bold': True} | ({'fill': 'DCE8F6'} if i == n - 1 else {})), (pc(cov[i], 1), fx(tone(cov[i], .95))), (pc(sdp[i], 0), fx(tone(sdp[i], .4))), (pc(stt[i], 2), fx(tone(stt[i], .0075, None, False))), (pc(str_[i], 1), fx(tone(str_[i], .05, None, False))), (f'{sum(ok)}/4', {'bold': True})])
    table(sl, 0.5, 1.3, 12.3, ['UNIT' if area != 'ALL' else 'DISTRICT', 'COVERAGE ≥ 95%', 'SAME-DAY ≥ 40%', 'STILL VS TARGET ≤ 0.75%', 'STILL VS RECORDED ≤ 5%', 'MET'], rows, [2.2, 1.6, 1.6, 1.8, 1.8, 1], row_h=0.55, head_h=0.7, size=13, head_size=11, zebra=True, align=['l'] + ['c'] * 5)
    # comparison with last two
    def agg(r, sel):
        u = P(ucr(r), sel); icm = [x for x in DATA['icm'] if x['r'] == r and x['y'] in DAYS and (area == 'ALL' or x['d'] == area)]
        icm = P(icm, sel)
        return (div(sm(u, 'cv'), sm(u, 'tg')), div(sm(u, 'sdc'), sm(u, 'rm')), div(sm(u, 'sm'), sm(u, 'tg')), div(sm(icm, 'vac'), sm(icm, 'seen')))
    sl = new('Comparison with the last two campaigns', f'{where} · {RS[0].replace(" 2026","")}, {RS[1].replace(" 2026","")} and {camp.replace(" 2026","")}', 'Coverage, same-day missed coverage and still missed (of target) include catch-up, leftover and unrecorded coverage for every campaign. ICM recall: vaccinated / checked on recall.')
    hd = [''] ; rows = []
    cols = ['Coverage %', 'Same-day missed %', 'Still missed % of target', 'ICM recall %']; gl = ['', ''] ;
    head = ['UNIT'] + [f'{c} · {r.replace(" 2026","")}' for c in cols for r in RS]
    for i, c in enumerate(CL):
        v = [agg(r, SELS[i]) for r in RS]; row = [(c, {'bold': True} | ({'fill': 'E4EEEC'} if i == n - 1 else {}))]
        for k in range(4):
            for j in range(3):
                x = v[j][k]; st = {'bold': j == 2} | (tone(x, .95, .9) if k == 0 and j == 2 else tone(x, .4, None) if k == 1 and j == 2 else tone(x, .0075, None, False) if k == 2 and j == 2 else tone(x, .9, .85) if k == 3 and j == 2 else {})
                row.append((pc(x, 2 if k == 2 else 1 if k != 1 else 0), st))
        rows.append(row)
    table(sl, 0.4, 1.3, 12.5, head, rows, [1.7] + [0.9] * 12, row_h=0.5, head_h=0.95, size=11.5, head_size=9.5, zebra=True, align=['l'] + ['c'] * 12)
    # ICM
    icm = [x for x in DATA['icm'] if x['r'] == R and x['y'] in DAYS and (area == 'ALL' or x['d'] == area)]
    f = lambda k: [sm(P(icm, s), k) for s in SELS]
    cl_, seen, vac, fmv, ts, ff = f('cl'), f('seen'), f('vac'), f('fm'), f('ts'), f('ff')
    rec = [div(a, b) for a, b in zip(vac, seen)]; fms = [div(a, b) for a, b in zip(fmv, ts)]
    sl = new('ICM recall and finger-mark check', f'{where} · {camp} · ICM days 1 to 4', 'Source: ICM household clusters. Recall benchmark 90%; finger-mark benchmark 95%. FFM = fake finger marking.')
    rows = [trow('Clusters taken', cl_), trow('Children checked on recall', seen), trow('Vaccinated on recall', vac), trow('Recall %', rec, lambda v: pc(v, 1), lambda v: tone(v, .9, .85)), trow('Children FM seen', ts),
            trow('Children FM vaccinated', fmv), trow('FM seen %', fms, lambda v: pc(v, 1), lambda v: tone(v, .95, .9)), trow('FFM (fake finger marking)', ff)]
    table(sl, 0.5, 1.3, 12.3, hdr(), rows, wd, row_h=0.55, head_h=0.55, size=12.5, head_size=11, zebra=True, align=['l'] + ['c'] * n)
    sl = new(f'ICM recall by {"district" if area == "ALL" else "tehsil"}, {camp}', f'{where} · benchmark 90%', 'Recall = children vaccinated / children checked on recall in ICM clusters.')
    ch = bar_chart(sl, 0.7, 1.3, 11.9, 5.0, CL, [('Recall', [v or 0 for v in rec])], ['13716A'], kind='col', fmt='0%', vmin=0.6, vmax=1.02, lsize=12, font=12)
    point_colors(ch, 0, ['1F8A5B' if (v or 0) >= .9 else 'C0392B' for v in rec])
    # ICM UC list: recall < 90
    uclist('UCs below 90% ICM recall', f'{where} · {camp}', lambda x: x.get('is') and x.get('rc') is not None and x['rc'] < 0.9, [1.3, 1.6, 2.4, 1.2, 1.2, 1.2],
           ['District', 'Tehsil', 'UC', 'Children checked', 'Vaccinated', 'Recall %'], lambda x: [x['d'].title(), x['t'].title(), x['u'], nf(x['is']), nf(x['iv']), (pc(x['rc'], 1), LOW)],
           'Source: ICM household clusters by UC. Benchmark: recall at least 90%.', lambda x: x['rc'])
    # NT / TVBMC
    nt = [sm(P(icm, s), 'nt') for s in SELS]; tv = [sm(P(icm, s), 'tv') for s in SELS]; nth = [sm(P(icm, s), 'nth') for s in SELS]
    ucs_nt = [sum(1 for x in P(uc, s) if (x.get('nt') or 0) > 0) for s in SELS]; ucs_tv = [sum(1 for x in P(uc, s) if (x.get('tv') or 0) > 0) for s in SELS]
    ucs_lr = [sum(1 for x in P(uc, s) if x.get('rc') is not None and x['rc'] < .9) for s in SELS]; ucn = [len(P(uc, s)) for s in SELS]
    sl = new('ICM findings: NTs, TVBMCs and UCs below benchmark', f'{where} · {camp}', 'NT = non-trusted (non-vaccinating) houses; TVBMC = team vaccinated but missed child. UC counts are UCs with at least one finding.')
    rows = [trow('Children in NT houses', nt), trow('NT houses', nth), trow('TVBMC children', tv), trow('UCs with NTs', ucs_nt), trow('UCs with TVBMC children', ucs_tv), trow('UCs below 90% recall', ucs_lr), trow('UCs in ' + ('district' if area != 'ALL' else 'division / district'), ucn)]
    table(sl, 0.5, 1.3, 12.3, hdr(), rows, wd, row_h=0.6, head_h=0.55, size=12.5, head_size=11, zebra=True, align=['l'] + ['c'] * n)
    uclist('UCs where NTs or TVBMC children were identified', f'{where} · {camp}', lambda x: (x.get('nt') or 0) > 0 or (x.get('tv') or 0) > 0, [1.3, 1.6, 2.4, 1.2, 1.2],
           ['District', 'Tehsil', 'UC', 'Children in NT houses', 'TVBMC children'], lambda x: [x['d'].title(), x['t'].title(), x['u'], (nf(x.get('nt')), LOW if (x.get('nt') or 0) else {}), (nf(x.get('tv')), LOW if (x.get('tv') or 0) else {})],
           'Source: ICM household clusters by UC.', lambda x: -((x.get('nt') or 0) + (x.get('tv') or 0)), cap=30)
    # catch-up clusters
    cup = [x for x in DATA['cup'] if x['r'] == R and x['y'] in DAYS and (area == 'ALL' or x['d'] == area)]
    icz = [x for x in DATA['icz'] if x['r'] == R and x['y'] in DAYS and (area == 'ALL' or x['d'] == area)]
    sl = new('Catch-up clusters: 0/0 and locked houses', f'{where} · {camp} · monitors re-checked the 0/0 (zero-dose) and locked houses listed by the teams', 'Matched = the monitor confirmed what the team recorded for the 0/0 or locked house. Not matched = the monitor finding differed.')
    clc = [sm(P(cup, s), 'cl') for s in SELS]; hhc = [sm(P(icz, s), 'ck') for s in SELS]; nmc = [sm(P(icz, s), 'nm') for s in SELS]
    iu = [x for x in DATA['iczu'] if x['r'] == R and (area == 'ALL' or x['d'] == area)]
    ucm = [len({(x['d'], x['u']) for x in P(iu, s)}) for s in SELS]
    rows = [trow('Clusters', clc), trow('HH checked', hhc), trow('HH not matched', nmc, nf, lambda v: LOW if v else {}), trow('% not matched', [div(a, b) for a, b in zip(nmc, hhc)], lambda v: pc(v, 2)), trow('UCs with mismatch', ucm)]
    table(sl, 0.5, 1.3, 12.3, hdr(), rows, wd, row_h=0.6, head_h=0.55, size=13, head_size=11, zebra=True, align=['l'] + ['c'] * n)
    # ---------------------------------------------------------------- PART 5: post-campaign
    divider(5, 'Post-campaign indicators', f'{where}: LQAS and market survey for NID Dec 2026')
    # ---- LQAS
    lqa = lambda rr_: [x for x in DATA['uc'] if x['r'] == rr_ and x.get('lq') and (area == 'ALL' or x['d'] == area)]
    def lqagg(rows):
        n_ = len(rows); ps = sum(1 for x in rows if x['lq'] == 'Pass'); it = sum(1 for x in rows if x['lq'] == 'Intermediate'); fl = sum(1 for x in rows if x['lq'] == 'Fail')
        return dict(n=n_, ps=ps, it=it, fl=fl, pp=div(ps, n_), lm=sm(rows, 'lm'), l=[sm(rows, f'l{k}') for k in range(1, 7)])
    lqd = lqa(R)
    if not lqd:
        sl = new(f'LQAS, {camp}', f'{where}', 'Source: LQAS, one lot per sampled UC.')
        callout(sl, 0.7, 1.5, 11.9, 1.6, [[(f'No LQAS lots were sampled in {where} in NID Dec 2026, so there is no LQAS result for this round.', {'size': 16})]], 'LQAS', 'gold', size=16)
    else:
        Lu = labs + [totlab]
        la = [lqagg([x for x in lqd if (lambda y: s_({'d': y['d'], 't': y['t']}))(x)]) for s_ in SELS]
        sl = new(f'LQAS result by {"district" if area == "ALL" else "tehsil"}, {camp}', f'{where} · one lot per sampled UC', 'Source: LQAS. Benchmark: every lot passes. Lots sampled only in the UCs selected for LQAS; units with no lot show a dash.')
        rows = [[(c, {'bold': True} | ({'fill': 'E4EEEC'} if i == n - 1 else {})), nf(m['n']) if m['n'] else '–', nf(m['ps']) if m['n'] else '–', (nf(m['it']), LOW if m['it'] else {}) if m['n'] else '–', (nf(m['fl']), LOW if m['fl'] else {}) if m['n'] else '–',
                 (pc(m['pp'], 0), tone(m['pp'], 1.0, 0.8)) if m['n'] else '–', nf(m['lm']) if m['n'] else '–'] for i, (c, m) in enumerate(zip(Lu, la))]
        table(sl, 0.5, 1.3, 12.3, ['', 'Lots sampled', 'Pass', 'Intermediate', 'Fail', 'Passed %', 'Missed children found'], rows, [2.6, 1.5, 1.4, 1.6, 1.4, 1.6, 2.2], row_h=0.55, head_h=0.7, size=12.5, head_size=11, zebra=True, align=['l'] + ['c'] * 6)
        sl = new('LQAS by campaign', f'{where} · lots sampled and result', 'Source: LQAS, all compared campaigns. Benchmark: every lot passes.')
        rows = []
        for rr_ in ['NID Apr 2026', 'SNID May 2026', 'SNID Sep 2026', 'SNID Nov 2026', R]:
            m = lqagg(lqa(rr_)); hot = {'fill': 'E4EEEC'} if rr_ == R else {}
            rows.append([(rr_.replace(' 2026', ''), {'bold': True} | hot), nf(m['n']) if m['n'] else '–', nf(m['ps']) if m['n'] else '–', nf(m['it']) if m['n'] else '–', nf(m['fl']) if m['n'] else '–', (pc(m['pp'], 0), tone(m['pp'], 1.0, 0.8)) if m['n'] else '–', nf(m['lm']) if m['n'] else '–'])
        table(sl, 0.5, 1.3, 12.3, ['CAMPAIGN', 'Lots sampled', 'Pass', 'Intermediate', 'Fail', 'Passed %', 'Missed children found'], rows, [2.2, 1.6, 1.4, 1.7, 1.4, 1.6, 2.4], row_h=0.6, head_h=0.7, size=13, head_size=11, zebra=True, align=['l'] + ['c'] * 6)
        uclist('UCs that did not pass LQAS', f'{where} · {camp}', lambda x: x.get('lq') and x['lq'] != 'Pass', [1.3, 1.6, 2.4, 1.4, 1.1, 1.0, 0.9, 1.0, 1.0],
               ['District', 'Tehsil', 'UC', 'Result', 'Missed', 'Away', 'Refused', 'Team missed', 'Not visited'], lambda x: [x['d'].title(), x['t'].title(), x['u'], (x['lq'], LOW), nf(x['lm']), nf(x['l1']), nf(x['l2']), nf(x['l3']), nf(x['l4'])],
               'Source: LQAS. Missed = children found without a finger mark in the sampled lot; reasons as recorded by the LQAS team.', lambda x: -(x['lm'] or 0))
        RS_ = [('Child away', 0, '2F6DB5'), ('Refused', 1, '6B4FA3'), ('Team missed child', 2, 'E3A72F'), ('Team did not visit', 3, 'C0392B'), ('Newborn', 4, '8A9996'), ('Newly arrived or migrant', 5, '1F8A5B')]
        sl = new(f'LQAS missed children by reason, {camp}', f'{where}', 'Source: LQAS. Children found missed in the sampled lots, by reason recorded.')
        if sum(m['lm'] for m in la):
            bar_chart(sl, 0.7, 1.3, 11.9, 5.0, Lu, [(nm_, [m['l'][k] for m in la]) for nm_, k, c_ in RS_], [c_ for _, _, c_ in RS_], kind='bar', stacked=True, fmt='0', lsize=12, font=12, gap=45)
        else: callout(sl, 0.5, 1.4, 12.3, 1.2, 'No missed children were found in the LQAS lots.', 'Result', 'pass')
    ms = [x for x in DATA['ms'] if x['Campaign'] == R and (area == 'ALL' or x['District'] == area)]
    mu = (lambda s: (lambda x: s({'d': x['District'], 't': x['Tehsil']})))
    MS = [(lambda x, s=s: s({'d': x['District'], 't': x['Tehsil']})) for s in SELS]
    def msrow(rows):
        ck, mk, mi = sm(rows, 'child_0_59_checked'), sm(rows, 'child_0_59_marked'), sm(rows, 'total_missed')
        return dict(n=len(rows), ck=ck, mk=mk, mp=div(mk, ck), mi=mi, tn=sm(rows, 'team_not_visited'), tm=sm(rows, 'team_missed_child'), aw=sm(rows, 'child_away'), rf=sm(rows, 'refusal'), ot=sm(rows, 'other'))
    mr = [msrow(P(ms, s)) for s in MS]
    sl = new(f'Market survey, {camp}: by {"district" if area == "ALL" else "tehsil"}', f'{where} · children checked at markets, hospitals and other sites for the finger mark', 'Source: market survey. Benchmark: finger-marked at least 95%.')
    rows = [[(c, {'bold': True} | ({'fill': 'E4EEEC'} if i == n - 1 else {})), nf(m['n']), nf(m['ck']), nf(m['mk']), (pc(m['mp'], 1), tone(m['mp'], .95, .9)), nf(m['mi']), nf(m['tn']), nf(m['tm']), nf(m['aw']), nf(m['rf']), nf(m['ot'])] for i, (c, m) in enumerate(zip(CL, mr))]
    table(sl, 0.5, 1.3, 12.3, ['', 'Sites', 'Checked', 'Finger-marked', 'Marked %', 'Missed', 'Team did not visit', 'Team missed child', 'Child away', 'Refusal', 'Other'], rows, [1.9] + [1] * 10, row_h=0.55, head_h=0.7, size=12.5, head_size=10.5, zebra=True, align=['l'] + ['c'] * 10)
    sl = new(f'Market survey, {camp}: missed children by reason', f'{where}', 'Source: market survey. Missed = checked children without a finger mark.')
    reasons = [('Team did not visit', 'tn', 'C0392B'), ('Team missed child', 'tm', 'E3A72F'), ('Child away', 'aw', '2F6DB5'), ('Refusal', 'rf', '6B4FA3'), ('Other', 'ot', '8A9996')]
    if sum(m['mi'] for m in mr):
        bar_chart(sl, 0.7, 1.3, 11.9, 5.0, CL, [(nm_, [m[k] for m in mr]) for nm_, k, c_ in reasons], [c_ for _, _, c_ in reasons], kind='bar', stacked=True, fmt='0', lsize=12, font=12, gap=45)
    else: callout(sl, 0.5, 1.4, 12.3, 1.2, 'No missed children were found in the market survey.', 'Result', 'pass')
    sl = new('Market survey by campaign', f'{where}', 'Source: market survey, all sites of the area. Reasons for missing are numbers of children.')
    rows = []
    for rr in ['NID Apr 2026', 'SNID May 2026', 'SNID Sep 2026', 'SNID Nov 2026', R]:
        m = msrow([x for x in DATA['ms'] if x['Campaign'] == rr and (area == 'ALL' or x['District'] == area)])
        rows.append([(rr.replace(' 2026', ''), {'bold': True} | ({'fill': 'E4EEEC'} if rr == R else {})), nf(m['n']), nf(m['ck']), nf(m['mk']), (pc(m['mp'], 1), tone(m['mp'], .95, .9)), nf(m['mi']), nf(m['tn']), nf(m['tm']), nf(m['aw']), nf(m['rf']), nf(m['ot'])])
    table(sl, 0.5, 1.3, 12.3, ['CAMPAIGN', 'Sites', 'Checked', 'Finger-marked', 'Marked %', 'Missed', 'Team did not visit', 'Team missed child', 'Child away', 'Refusal', 'Other'], rows, [1.6] + [1] * 10, row_h=0.6, head_h=0.7, size=12.5, head_size=10.5, zebra=True, align=['l'] + ['c'] * 10)
    sl = new('Still to follow for NID Dec 2026', f'{where}', None)
    callout(sl, 0.7, 1.5, 11.9, 3.4, [[('High risk assessment (HRA): no NID Dec 2026 assessment has been received. The SNID Sep to SNID Nov HRA remains the latest.', {'size': 15})],
                                       [('Maps (UC coverage and ICM maps) are not included in this version.', {'size': 15})]], 'Not yet available', 'gold', size=15)
    # ---------------------------------------------------------------- contents (new slide, moved to position 2) and numbering
    cs = new('Contents', f'{where} · Post Campaign Review and Pre-Campaign Readiness · NID Dec 2026')
    items = [('1', 'Polio update and operational profile', 'Global and Pakistan update, polio cases, spot map, operational profile'),
             ('2', 'Divisional profile' if area == 'ALL' else 'District profile', 'Districts, tehsils, UCs, target population and teams'),
             ('3', 'Pre-campaign indicators', 'NID Dec readiness: NEAP, AIC and team trainings, MPQA'),
             ('4', 'Intra-campaign indicators', 'Coverage, missed children, benchmarks, comparison with last two campaigns, ICM'),
             ('5', 'Post-campaign indicators', 'LQAS and market survey')]
    for k, (a, b, c_) in enumerate(items):
        y = 1.4 + k * 1.0
        r_ = rect(cs, 0.9, y, 0.7, 0.7, C['gold'], shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2); shape_text(r_, a, 22, True, 'teal')
        text(cs, 1.9, y - 0.02, 10.5, 0.4, b, 20, True, 'teal'); text(cs, 1.9, y + 0.38, 10.5, 0.35, c_, 13, False, 'muted')
    lst = p.slides._sldIdLst; el = list(lst)[-1]; lst.remove(el); lst.insert(1, el)
    # title slide
    for sh in p.slides[0].shapes:
        if sh.has_text_frame:
            for para in sh.text_frame.paragraphs:
                for r in para.runs:
                    if 'SNID Nov 2026' in r.text: r.text = r.text.replace('SNID Nov 2026', 'NID Dec 2026')
                    if 'HRA' in r.text and '·' in r.text: r.text = 'Polio update · Profile · Pre-campaign readiness · Intra-campaign · Post-campaign'
    # footers and numbers
    for i, s in enumerate(p.slides, 1):
        for sh in s.shapes:
            if sh.has_text_frame and sh.top > Inches(7):
                t = sh.text_frame.text.strip()
                if t.isdigit(): r = sh.text_frame.paragraphs[0].runs; r[0].text = str(i); [setattr(x, 'text', '') for x in r[1:]]
                elif 'Post Campaign Review' in t:
                    r = sh.text_frame.paragraphs[0].runs; r[0].text = footer; [setattr(x, 'text', '') for x in r[1:]]
    # strip chart workbooks of the appended charts (keeps files small)
    for s in list(p.slides)[-40:]:
        for sh in s.shapes:
            if sh.has_chart:
                cp = sh.chart.part; ed = cp._element.find(qn('c:externalData'))
                if ed is not None: rid = ed.get(qn('r:id')); cp._element.remove(ed); cp.drop_rel(rid)
    return p

if __name__ == '__main__':
    areas = sys.argv[1:] or ['ALL'] + DS
    for a in areas:
        p = build(a); buf = io.BytesIO(); p.save(buf)
        open(os.path.join(ROOT, 'decks', f'{a}_pcr_dec.pptx.txt'), 'w').write(base64.b64encode(buf.getvalue()).decode())
        open(f'/tmp/{a}_pcr_dec.pptx', 'wb').write(buf.getvalue()); print(a, len(p.slides), flush=True)
