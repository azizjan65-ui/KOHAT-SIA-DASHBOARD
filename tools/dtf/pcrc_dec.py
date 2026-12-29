"""Post Campaign Review comparison decks that include NID Dec 2026 (NID Apr dropped from the comparison).
Usage (repo root): python3 tools/dtf/pcrc_dec.py [AREA ...] [--combos may-sep-dec,...]   -> decks/<AREA>_pcrc_<combo>.pptx.txt
Starts from the existing deck whose campaign list equals the combo with 'dec' replaced by 'apr' (keeps polio update / profile, MPQA UC lists, HRA and the
NID Dec readiness part), drops its campaign-comparison slides and rebuilds them for the new campaign set from index.html DATA (UC coverage incl. catch-up,
leftover and unrecorded coverage; ICM; MPQA; readiness; training monitoring; LQAS; market survey)."""
import sys, os, io, re, json, base64, copy
sys.path.insert(0, os.path.dirname(__file__))
from lib import *
from pcrlib import *
import pcr3, pcr4
from pcr3 import ROUNDS, short
import pcr_dec as PD
from pcr_dec import DATA, DS, DAYS, pc, nf, div, sm, TOT, LOW
from pptx import Presentation
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.abspath(os.path.join(HERE, '..', '..'))
KEY = {'apr': 'NID Apr 2026', 'may': 'SNID May 2026', 'sep': 'SNID Sep 2026', 'nov': 'SNID Nov 2026', 'dec': 'NID Dec 2026'}
COMBOS = ['may-sep-dec', 'may-nov-dec', 'sep-nov-dec', 'may-dec', 'sep-dec', 'nov-dec', 'may-sep-nov-dec']
AREAS = ['ALL'] + DS

def units(area):
    if area == 'ALL': return [(d.title(), (lambda x, d=d: x.get('d') == d)) for d in DS] + [('Division', lambda x: True)]
    ts = sorted({x['t'] for x in DATA['uc'] if x['r'] == PD.R and x['d'] == area})
    return [(t.title(), (lambda x, t=t: (x.get('t') or '').upper() == t.upper())) for t in ts] + [(area.title() + ' total', lambda x: True)]

def UC(area, r): return [x for x in DATA['uc'] if x['r'] == r and (area == 'ALL' or x['d'] == area)]
def ICM(area, r): return [x for x in DATA['icm'] if x['r'] == r and x['y'] in DAYS and (area == 'ALL' or x['d'] == area)]
def sel(rows, f): return [x for x in rows if f(x)]

# ---------------------------------------------------------------- grouped (unit x campaign) tables
def grouped_slides(p, tpl, area, camps, title, subtitle_note, rowdefs, size=11, row_h=0.4, per=3):
    """rowdefs: list of (label, fn(uc_rows, icm_rows) -> (text, style)).  Units are chunked 'per' to a slide; the total goes with the last chunk."""
    U = units(area); chunks = [U[i:i + per] for i in range(0, len(U), per)]
    if len(chunks) > 1 and len(chunks[-1]) == 1 and chunks[-1][0][0].endswith(('total', 'Division')):
        last = chunks.pop(); chunks[-1] = chunks[-1] + last   # keep the total with the previous units (up to 4 units)
    out = []; k = len(camps)
    ucs = {c: UC(area, c) for c in camps}; icms = {c: ICM(area, c) for c in camps}
    for n, ch in enumerate(chunks):
        sl = new_slide(p, tpl, title + (f' ({n+1} of {len(chunks)})' if len(chunks) > 1 else '')); out.append(sl)
        hdr = ['Indicator'] + [short(c) for _ in ch for c in camps]; groups = [('', 1)] + [(nm, k) for nm, _ in ch]
        rows = []
        for lab, fn in rowdefs:
            r = [lab]
            for nm, f in ch:
                for c in camps: r.append(fn(sel(ucs[c], f), sel(icms[c], f)))
            rows.append(r)
        nc = len(hdr) - 1; w = 12.4
        table(sl, 0.45, 1.3, w, hdr, rows, [2.9] + [(w - 2.9) / nc] * nc, row_h=row_h, head_h=0.38, size=size, head_size=9.5, align=['l'] + ['c'] * nc, groups=groups, floor=9, bold_last=False)
        text(sl, 0.45, 6.78, 12.4, 0.3, subtitle_note, 10, False, 'muted', italic=True)
    return out

def S(f, fmt=nf): return lambda u, i: fmt(f(u, i))
def P_(num, den, p=0, good=None, mid=None, hi=True):
    def fn(u, i):
        v = div(num(u, i), den(u, i))
        return (pc(v, p), tone(v, good, mid, hi) if good is not None else {}) if v is not None else '–'
    return fn
def N(key, src='u'):
    def fn(u, i):
        rows = u if src == 'u' else i
        return nf(sm(rows, key)) if any(x.get(key) is not None for x in rows) else '–'
    return fn

def reach_rows():
    t = lambda u, i: sm(u, 'tg')
    return [('Target (under 5 years children)', N('tg')), ('Children covered', N('cv')), ('Coverage %', P_(lambda u, i: sm(u, 'cv'), t, 0, .95, .9)),
            ('Recorded missed', N('rm')), ('Covered missed', N('cm')), ('Still missed', N('sm')),
            ('Same-day missed coverage %', P_(lambda u, i: sm(u, 'sdc'), lambda u, i: sm(u, 'rm'), 0, .5, .4))]
def missed_rows():
    return [('NA recorded', N('rn')), ('Refusals recorded', N('rr')), ('Recorded missed', N('rm')), ('Covered missed', N('cm')), ('Still NA', N('stna')), ('Still refusals', N('stref')),
            ('Still missed', N('sm')), ('Leftover recorded', N('lor')), ('LO covered', N('loc')), ('Still leftover (LO)', N('lo')),
            ('Total still missed (still missed + still LO)', lambda u, i: nf(sm(u, 'sm') + sm(u, 'lo')) if u else '–')]
def other_rows():
    return [('MMP coverage', N('mb')), ('Guest coverage', N('gs')), ('School coverage', N('sc')), ('Fixed site coverage', N('fx')), ('Transit site coverage', N('tr')), ('Unrecorded coverage', N('ucv'))]
def icm_rows():
    return [('Clusters taken', N('cl', 'i')), ('Children checked on recall', N('seen', 'i')), ('Vaccinated on recall', N('vac', 'i')),
            ('Recall %', P_(lambda u, i: sm(i, 'vac'), lambda u, i: sm(i, 'seen'), 1, .9, .85)), ('Children FM seen', N('ts', 'i')), ('Children FM vaccinated', N('fm', 'i')),
            ('FM seen %', P_(lambda u, i: sm(i, 'fm'), lambda u, i: sm(i, 'ts'), 1, .95, .9)), ('FFM (fake finger marking)', N('ff', 'i')),
            ('Poorly covered areas', N('pa', 'i')), ('Missed areas', N('ma', 'i')), ('No response HH', N('nr', 'i')), ("HH don't want to participate", N('dw', 'i'))]

# ---------------------------------------------------------------- what happened to missed children
def what_happened(p, tpl, area, camps):
    U = units(area); k = len(camps); sl = new_slide(p, tpl, 'What happened to missed children by ' + ('district' if area == 'ALL' else 'tehsil'))
    ucs = {c: UC(area, c) for c in camps}
    hdr = [('District' if area == 'ALL' else 'Tehsil')] + [f'{short(c)}\n{l}' for c in camps for l in ('Same day', 'Later', 'Still missed')]
    rows = []
    for nm, f in U:
        r = [nm]
        for c in camps:
            u = sel(ucs[c], f); rm = sm(u, 'rm'); a = div(sm(u, 'sdc'), rm); st = div(sm(u, 'sm'), rm)
            if a is None: r += ['–'] * 3; continue
            r += [pc(a), pc(max(0, 1 - a - st)), (pc(st), tone(st, .05, .1, hi=False))]
        rows.append(r)
    nc = len(hdr) - 1
    table(sl, 0.45, 1.3, 12.4, hdr, rows, [1.7] + [10.7 / nc] * nc, row_h=0.5, head_h=0.6, size=11, head_size=9, align=['l'] + ['c'] * nc, bold_last=True, floor=9)
    text(sl, 0.45, 6.78, 12.4, 0.3, 'Share of recorded missed children covered the same day, covered later in the campaign, or still missed (benchmark: still missed 5% or less).', 10, False, 'muted', italic=True)
    return sl

def top_refusals(p, tpl, area, r):
    rows = sorted(UC(area, r), key=lambda x: -(x.get('stref') or 0))[:10]
    sl = new_slide(p, tpl, f'Top 10 UCs with the most still refusals: {short(r)}')
    tb = [[x['d'].title(), x['t'].title(), x['u'], nf(x.get('rr')), nf(x.get('stref')), pc(div(x.get('stref') or 0, x.get('tg')), 2)] for x in rows]
    table(sl, 0.45, 1.3, 12.4, ['District', 'Tehsil', 'UC', 'Refusals recorded', 'Still refusals', 'Still refusals % of target'], tb, [1.5, 1.8, 2.6, 1.6, 1.4, 2.0], row_h=0.42, head_h=0.5, size=12, head_size=10.5, align=['l', 'l', 'l', 'c', 'c', 'c'], floor=9)
    text(sl, 0.45, 6.78, 12.4, 0.3, 'Source: UC coverage data, still refusals after catch-up (latest campaign of the comparison).', 10, False, 'muted', italic=True)
    return sl

def below_bench(p, tpl, area, camps):
    U = units(area); ucs = {c: UC(area, c) for c in camps}; sl = new_slide(p, tpl, 'UCs below the coverage benchmarks, by ' + ('district' if area == 'ALL' else 'tehsil'))
    hdr = [('District' if area == 'ALL' else 'Tehsil')] + [f'{short(c)}\n{l}' for c in camps for l in ('Below 95%', 'Below 40%')]
    rows = []
    for nm, f in U:
        r = [nm]
        for c in camps:
            u = sel(ucs[c], f)
            if not u: r += ['–', '–']; continue
            a = sum(1 for x in u if x.get('tg') and x['cv'] / x['tg'] < .95)
            b = sum(1 for x in u if x.get('rm') and (div(x.get('sdc'), x.get('rm')) or 0) < .4)
            r += [(f'{a} of {len(u)}', LOW if a else {}), (f'{b} of {len(u)}', LOW if b else {})]
        rows.append(r)
    nc = len(hdr) - 1
    table(sl, 0.45, 1.3, 12.4, hdr, rows, [1.7] + [10.7 / nc] * nc, row_h=0.5, head_h=0.6, size=11, head_size=9, align=['l'] + ['c'] * nc, bold_last=True, floor=9)
    text(sl, 0.45, 6.78, 12.4, 0.3, 'Number of UCs below the benchmark, of all UCs reporting. Coverage benchmark 95% (including catch-up, leftover and unrecorded coverage); same-day missed coverage benchmark 40%. The UC lists of NID Dec 2026 are in the single-campaign deck.', 10, False, 'muted', italic=True)
    return sl

# ---------------------------------------------------------------- readiness / MPQA / team training
RK = DATA['rdyk']
import ready
RIND = [(k, lab, g, b) for k, lab, g, b in ready.RIND]
def rdy_mean(area, r, f, k):
    rows = [x for x in DATA['rdy'] if x['r'] == r and (area == 'ALL' or x['d'] == area) and f(x)]
    i = RK.index(k); v = [x['v'][i] for x in rows if x['v'][i] is not None]
    return sum(v) / len(v) if v else None

def readiness(p, tpl, area, camps):
    sl = new_slide(p, tpl, 'Readiness indicators by ' + ('district and ' if area == 'ALL' else '') + 'campaign')
    lc = camps[-1]; where = 'Kohat Division' if area == 'ALL' else area.title()
    if area == 'ALL':
        cols = [(f'{short(c)}\nDivision', c, (lambda x: True)) for c in camps[:-1]] + [(f'{short(lc)}\n{nm}', lc, f) for nm, f in units(area)]
    else:
        cols = [(short(c), c, (lambda x: True)) for c in camps]
    hdr = ['Group', 'Indicator', 'Bench-\nmark'] + [c[0] for c in cols]; tb = []
    for k, lab, g, b in RIND:
        row = [g, lab, (f'{b*100:.0f}%', {'fill': 'DCE9F7', 'bold': True})]
        for _, c, f in cols:
            v = rdy_mean(area, c, f, k)
            row.append((f'{v:.1f}%', tone(v / 100, b - 1e-9)) if v is not None else '–')
        tb.append(row)
    nc = len(cols); rh = min(0.33, 4.9 / (len(tb) + 1.4))
    text(sl, 0.45, 1.18, 12.4, 0.3, 'NEAP readiness: ' + (f'Division by campaign, and every district for {short(lc)}' if area == 'ALL' else f'{where} by campaign') + ' (average of UC-level readiness)', 12.5, True, 'teal')
    table(sl, 0.45, 1.55, 12.45, hdr, tb, [1.5, 3.0, 0.7] + [(12.45 - 5.2) / nc] * nc, row_h=rh, head_h=0.5, size=10.5, head_size=9, align=['l', 'l', 'c'] + ['c'] * nc, first_bold=False, floor=9)
    text(sl, 0.45, 6.78, 12.4, 0.3, 'Green = benchmark achieved, red = below the benchmark, blue = benchmark.', 10, False, 'muted', italic=True)
    return sl

def mpqa(p, tpl, area, camps):
    U = units(area); sl = new_slide(p, tpl, 'MPQA result by ' + ('district' if area == 'ALL' else 'tehsil') + ': ' + ' vs '.join(short(c) for c in camps))
    hdr = [('District' if area == 'ALL' else 'Tehsil')] + [f'{short(c)}\n{l}' for c in camps for l in ('Assessed', 'Pass / Int / Fail')]
    mq = {c: [x for x in DATA['mpq'] if x['r'] == c and (area == 'ALL' or x['d'] == area)] for c in camps}
    rows = []
    for nm, f in U:
        r = [nm]
        for c in camps:
            u = sel(mq[c], f)
            if not u: r += ['–', '–']; continue
            ps = sum(1 for x in u if x['mp'] >= 90); fl = sum(1 for x in u if x['mp'] < 70); it = len(u) - ps - fl
            r += [str(len(u)), (f'{ps} / {it} / {fl}', {} if ps == len(u) else (LOW if fl else {'fill': C['watch_s'], 'color': C['watch'], 'bold': True}))]
        rows.append(r)
    nc = len(hdr) - 1
    table(sl, 0.45, 1.3, 12.4, hdr, rows, [1.7] + [10.7 / nc] * nc, row_h=0.5, head_h=0.6, size=11, head_size=9, align=['l'] + ['c'] * nc, bold_last=True, floor=9)
    text(sl, 0.45, 6.78, 12.4, 0.3, 'Source: MPQA. Pass = micro plan score 90 or more; intermediate 70 to 89; fail below 70. Benchmark: every UC assessed passes. – = no UC assessed.', 10, False, 'muted', italic=True)
    return sl

def team_trend(p, tpl, area, camps):
    sl = new_slide(p, tpl, 'Team training monitoring by campaign')
    key = 'DIVISION' if area == 'ALL' else area
    rows = []
    for c in camps:
        x = pcr4._dist_row(c, key)
        if not x: rows.append([short(c), '–', '–', '–', '–']); continue
        att = div(x['pa'], x['exp']); fe = div(x['fe'], x['pa']); u3 = div(x['du'][0], x['s'])
        rows.append([short(c), str(x['s']), (pc(att, 1), tone(att, .9, .8)), (pc(fe, 1), tone(fe, .5, .4)), (pc(u3), tone(u3, .05, .1, hi=False))])
    table(sl, 0.45, 1.3, 9.0, ['Campaign', 'Sessions', 'Attended %', 'Female %', 'Under 3 h'], rows, [1.6, 1.4, 1.6, 1.6, 1.6], row_h=0.5, head_h=0.5, size=12.5, head_size=11, align=['l'] + ['c'] * 4, floor=9)
    text(sl, 0.45, 6.78, 12.4, 0.3, 'Source: team training monitoring. Attendance benchmark 90%, female share 50%, sessions under 3 hours: lower is better. – = not monitored.', 10, False, 'muted', italic=True)
    return sl

def team_cmp_area(p, tpl, area, camps):
    sl = new_slide(p, tpl, 'Team training monitoring: indicators by campaign')
    rows = []
    for t in pcr4.TTI:
        vs = [(pcr4._dist_row(c, area) or {}).get('i', {}).get(t['k']) for c in camps]; vv = [v for v in vs if v is not None]
        if vv and min(vv) < 90: rows.append((t, vs, min(vv)))
    rows.sort(key=lambda r: r[2]); n = len(pcr4.TTI)
    if not rows:
        callout(sl, 0.6, 1.5, 12.1, 1.2, [[(f'All {n} team training indicators were at or above the 90% benchmark in every campaign.', {'size': 14})]], 'Indicators', 'pass'); return sl
    tb = [[t['g'], t['l']] + [(f'{v:.1f}%', tone(v / 100, .9, .75)) if v is not None else '–' for v in vs] for t, vs, _ in rows[:16]]
    text(sl, 0.45, 1.18, 12.4, 0.3, f'{len(rows)} of {n} indicators were below the 90% benchmark in at least one campaign (share of monitored sessions meeting the indicator)', 12.5, True, 'teal')
    rh = min(0.34, 4.9 / (len(tb) + 1)); k = len(camps)
    table(sl, 0.45, 1.55, 12.4, ['Group', 'Indicator'] + [short(c) for c in camps], tb, [2.8, 4.2] + [5.4 / k] * k, row_h=rh, head_h=0.4, size=11.5, head_size=10.5, align=['l', 'l'] + ['c'] * k, floor=9)
    text(sl, 0.45, 6.78, 12.4, 0.3, 'Green = 90% or more, yellow = 75 to 89%, red = below 75%. – = not monitored. Lowest first.' + (f' {len(rows) - 16} more indicators are below 90%.' if len(rows) > 16 else ''), 10, False, 'muted', italic=True)
    return sl

# ---------------------------------------------------------------- market survey
def market(p, tpl, area, camps):
    U = units(area); k = len(camps)
    ms = {c: [x for x in DATA['ms'] if x['Campaign'] == c and (area == 'ALL' or x['District'] == area)] for c in camps}
    def row(rows):
        ck, mk, mi = sm(rows, 'child_0_59_checked'), sm(rows, 'child_0_59_marked'), sm(rows, 'total_missed')
        return dict(ck=ck, mi=mi, tn=sm(rows, 'team_not_visited'), tm=sm(rows, 'team_missed_child'), aw=sm(rows, 'child_away'), rf=sm(rows, 'refusal'), ot=sm(rows, 'other'))
    sl = new_slide(p, tpl, 'Post campaign activities: market survey')
    hdr = [('District' if area == 'ALL' else 'Tehsil')]
    for c in camps: hdr += [f'{short(c)}\nChecked', f'{short(c)}\nNo mark %']
    rows = []
    for nm, f in U:
        r = [nm]
        for c in camps:
            m = row([x for x in ms[c] if f({'d': x['District'], 't': x['Tehsil']})]); fv = div(m['mi'], m['ck'])
            r += [nf(m['ck']) if m['ck'] else '–', (pc(fv, 1), tone(fv, .05, .1, hi=False)) if fv is not None else '–']
        rows.append(r)
    nc = len(hdr) - 1
    table(sl, 0.45, 1.2, 7.4, hdr, rows, [1.7] + [5.7 / nc] * nc, row_h=0.34, head_h=0.55, size=10.5, head_size=9.5, align=['l'] + ['c'] * nc, bold_last=True, floor=9)
    y2 = 1.2 + 0.55 + 0.34 * len(rows) + 0.25
    rcols = [('Team did not visit', 'tn'), ('Team missed child', 'tm'), ('Child away', 'aw'), ('Refusal', 'rf'), ('Other', 'ot')]
    tot = {c: row(ms[c]) for c in camps}
    rr = []
    for nmr, kk in rcols:
        r = [nmr]
        for c in camps: m = tot[c]; r += [nf(m[kk]) if m['ck'] else '–', pc(div(m[kk], m['mi'])) if m['mi'] else '–']
        rr.append(r)
    rr.append(['Total without a finger mark'] + sum([[nf(tot[c]['mi']) if tot[c]['ck'] else '–', '100%' if tot[c]['mi'] else '–'] for c in camps], []))
    text(sl, 0.45, y2 - 0.02, 7.4, 0.3, 'Why the child was not marked (all sites of the area)', 12, True, 'teal')
    rc = 2.4
    table(sl, 0.45, y2 + 0.3, 7.4, ['Reason'] + sum([[f'{short(c)}\nchildren', f'{short(c)}\nshare'] for c in camps], []), rr, [rc] + [(7.4 - rc) / (2 * k)] * (2 * k), row_h=0.3, head_h=0.45, size=10, head_size=8.5, bold_last=True, floor=8.5)
    lc = next((c for c in reversed(camps) if tot[c]['ck']), None)
    if lc:
        m = tot[lc]; top = max(rcols, key=lambda z: m[z[1]])
        pv = next((c for c in reversed(camps[:camps.index(lc)]) if tot[c]['ck']), None)
        txt = f"{short(lc)}: {(1 - m['mi'] / m['ck']) * 100:.1f}% of {m['ck']:,.0f} children checked had a finger mark; {m['mi']:,.0f} did not ({m['mi'] / m['ck'] * 100:.1f}%" + (f", against {tot[pv]['mi'] / tot[pv]['ck'] * 100:.1f}% in {short(pv)})" if pv else ')') + f'. The most common reason was "{top[0].lower()}" ({m[top[1]]:,.0f} children).'
        callout(sl, 8.05, 1.2, 4.85, 2.2, [[(txt, {'size': 12})]], 'Key message')
    text(sl, 0.45, 6.72, 12.4, 0.3, 'Market survey has no programme benchmark; the working benchmark used here is 5% or less of children checked without a finger mark (watch 5 to 10%, above 10% fails). Source: market survey data.', 10, False, 'muted', italic=True)
    return sl

# ---------------------------------------------------------------- deck
def replace_all(p, old_new):
    for s in p.slides:
        for sh in s.shapes:
            if sh.has_text_frame:
                for para in sh.text_frame.paragraphs:
                    for r in para.runs:
                        for o, n in old_new:
                            if o in r.text: r.text = r.text.replace(o, n)

def build(area, combo):
    cl = combo.split('-'); camps = [KEY[c] for c in cl]
    base_cl = ['apr'] + [c for c in cl if c != 'dec']
    base = os.path.join(ROOT, 'decks', f'{area}_pcrc_{"-".join(base_cl)}.pptx.txt')
    p = Presentation(io.BytesIO(base64.b64decode(open(base).read())))
    S_ = list(p.slides); T = [ttl(s) for s in S_]
    idx = lambda pat: next(i for i, t in enumerate(T) if re.search(pat, t))
    i_pre = idx(r'^#Pre-campaign'); i_intra = idx(r'^#Intra-campaign'); i_post = idx(r'^#Post-campaign'); i_rdy = idx(r'^#NID Dec 2026 pre-campaign readiness'); i_hra = next((i for i, t in enumerate(T) if t.startswith('#High risk')), i_rdy)
    keep_mpqa = [S_[i] for i in range(i_pre, i_intra) if re.search(r'^UCs (NEEDING|needing)|^Main issues in intermediate', T[i], re.I)]
    tpl = next(S_[i] for i in range(i_pre, i_intra) if re.search(r'^Readiness indicators', T[i]))
    log = []
    order = list(S_[:i_pre + 1])
    pre = []
    pre.append(pcr3.build_aic(p, area, camps, tpl, log))
    if area == 'ALL':
        pre += [x for x in (pcr4.aic_d(p, tpl, camps, log), pcr4.team_d(p, tpl, camps, None, log), pcr4.team_ind_d(p, tpl, camps, log)) if x is not None]
    else:
        pre += [team_trend(p, tpl, area, camps), team_cmp_area(p, tpl, area, camps)]
    pre += [readiness(p, tpl, area, camps), mpqa(p, tpl, area, camps)] + keep_mpqa
    intra = []
    note = 'Coverage, same-day missed coverage and still missed include catch-up, leftover and unrecorded coverage for every campaign. Red = below the benchmark (coverage 95%, same-day missed coverage 40%).'
    intra += grouped_slides(p, tpl, area, camps, 'Campaign reach and same-day performance', note, reach_rows(), row_h=0.55)
    intra += grouped_slides(p, tpl, area, camps, 'Missed children summary', 'Source: control room, catch-up, after catch-up and leftover data. LO = leftover (areas not reached during the campaign).', missed_rows(), size=10.5, row_h=0.4)
    intra += [what_happened(p, tpl, area, camps), top_refusals(p, tpl, area, camps[-1])]
    intra += grouped_slides(p, tpl, area, camps, 'Other coverages', 'Children vaccinated through each strategy as recorded in the control room; unrecorded coverage is included in total coverage.', other_rows(), row_h=0.6)
    intra += [below_bench(p, tpl, area, camps)]
    intra += grouped_slides(p, tpl, area, camps, 'ICM recall and finger-mark check', 'Source: ICM household clusters (ICM days 1 to 4). Recall benchmark 90%; finger-mark benchmark 95%. FFM = fake finger marking.', icm_rows(), size=10.5, row_h=0.36)
    intra += pcr3.build_icm(p, tpl, area, camps, 'pa', log) + pcr3.build_icm(p, tpl, area, camps, 'ma', log)
    post = [x for x in (pcr3.build_lqas(p, tpl, area, camps, log), market(p, tpl, area, camps)) if x is not None]
    order += pre + [S_[i_intra]] + intra + [S_[i_post]] + post + S_[i_hra:]
    reorder(p, order)
    # titles, footers, cover and contents
    old = 'NID Apr vs ' + ' vs '.join(short(c) for c in [KEY[c] for c in base_cl[1:]]) if base_cl[0] == 'apr' else None
    new = ' vs '.join(short(c) for c in camps)
    replace_all(p, [(old, new)] if old else [])
    replace_all(p, [('NID Apr vs ', '')])
    # dividers and contents
    n = 0
    for sl in p.slides:
        if is_divider(sl):
            tx = [sh for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
            if tx[0].text_frame.text.strip() == '3' and 'pre-campaign readiness' in tx[1].text_frame.text and area:
                pass
    renumber(p)
    return p, log

def main():
    global WRITE
    args = sys.argv[1:]; WRITE = '--write' in args; args = [x for x in args if x != '--write']; combos = COMBOS; areas = AREAS
    if '--combos' in args:
        i = args.index('--combos'); combos = args[i + 1].split(','); args = args[:i] + args[i + 2:]
    if args: areas = args
    for a in areas:
        for cb in combos:
            p, log = build(a, cb); buf = io.BytesIO(); p.save(buf)
            if WRITE: open(os.path.join(ROOT, 'decks', f'{a}_pcrc_{cb}.pptx.txt'), 'w').write(base64.b64encode(buf.getvalue()).decode())
            open(f'/tmp/pcrc/{a}_{cb}.pptx', 'wb').write(buf.getvalue()); print(a, cb, len(p.slides), '; '.join(log), flush=True)

if __name__ == '__main__':
    os.makedirs('/tmp/pcrc', exist_ok=True); main()
