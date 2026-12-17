"""NID Dec 2026 final campaign report, laid out like the SNID Nov report. Usage: python3 repgen2.py OUTDIR [AREA...]"""
import sys, json, os, collections, math
import repgen as G
from repgen import *   # data, helpers, colours
import matplotlib.patheffects as pe
GRN, ORG, RED = '#1E8449', '#D4A84B', '#C0392B'
MGRN, MORG, MRED = '#4DA27B', '#D4A84B', '#D9644F'
NAVY = '#2B2D6E'
HAL = [pe.withStroke(linewidth=1.6, foreground='white')]

def risk2(r):
    ach = n = 0
    for nme, g, p, z in RKI:
        if z and z(r): ach += 2; n += 1; continue
        v = g(r)
        if v is None or (isinstance(v, float) and math.isnan(v)): continue
        ach += p(v); n += 1
    pct = ach / (2 * n) if n else None
    return (None, None) if pct is None else (('Low' if pct >= .8 else 'Medium' if pct >= .6 else 'High'), pct)

def style_table_plain(t):  # no banding like the SNID Nov report
    pass

def tbl(doc, head, rows, widths=None, size=8.5, num_from=1, hl=False):
    t = doc.add_table(rows=1, cols=len(head)); t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = widths is None
    for j, h in enumerate(head):
        setcell(t.rows[0].cells[j], h, True, size, RGBColor(255, 255, 255), 'c' if j >= num_from else None); shade(t.rows[0].cells[j], PUR)
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        for j, v in enumerate(row):
            setcell(cells[j], v, hl and ri == len(rows) - 1, size, None, 'r' if j >= num_from else None)
            if hl and ri == len(rows) - 1: shade(cells[j], 'F2F2F6')
    if widths:
        for row in t.rows:
            for j, w in enumerate(widths): row.cells[j].width = Cm(w)
    sp = doc.add_paragraph(); sp.paragraph_format.space_after = Pt(2)
    return t
def cap(doc, txt):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = p.add_run(txt); r.italic = True; r.font.size = Pt(8.5); r.font.color.rgb = GREY; p.paragraph_format.space_after = Pt(6)
def note(doc, txt): P(doc, txt, italic=True, size=8.5, color=GREY)
def bpara(doc, txt): P(doc, txt, True, size=10, after=3)
def box(doc, txt, fill='E8EAF6', color=None):
    t = doc.add_table(rows=1, cols=1); t.alignment = WD_TABLE_ALIGNMENT.CENTER; c = t.rows[0].cells[0]; shade(c, fill); c.text = ''
    r = c.paragraphs[0].add_run(txt); r.bold = True; r.font.size = Pt(10); r.font.color.rgb = color or TEAL
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
def tiles(doc, items, size=16):
    kp = doc.add_table(rows=2, cols=len(items)); kp.style = 'Table Grid'; kp.alignment = WD_TABLE_ALIGNMENT.CENTER
    W = RGBColor(255, 255, 255)
    for j, (v, l, col) in enumerate(items):
        setcell(kp.rows[0].cells[j], v, True, size, W, 'c'); setcell(kp.rows[1].cells[j], l, True, 8, W, 'c'); shade(kp.rows[0].cells[j], col); shade(kp.rows[1].cells[j], col)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)

# ----- charts / maps -----
def hbar(labels, vals, thr, title, path, fmt='{:.1f}%', thrlabel=None, h=None, fs=9, invert_ok=False):
    n = len(labels); fig_, ax = plt.subplots(figsize=(7, h or max(1.6, .32 * n + .9)))
    ys = list(range(n))[::-1]
    cols = [GRN if (v is not None and v >= thr) else RED for v in vals]
    ax.barh(ys, [v or 0 for v in vals], color=cols, height=.62)
    for y, v in zip(ys, vals):
        if v is not None: ax.text(max(v - 1, 1), y, fmt.format(v), ha='right', va='center', color='white', fontsize=fs - 1.5, weight='bold')
    ax.axvline(thr, color=NAVY, ls='--', lw=1); ax.text(thr, n - .35, thrlabel or f'benchmark {thr:g}%', color=NAVY, fontsize=fs - 1.5, ha='center', va='bottom')
    ax.set_yticks(ys); ax.set_yticklabels(labels, fontsize=fs - 1); ax.set_xlim(0, 105); ax.tick_params(axis='x', labelsize=fs - 1.5)
    ax.set_ylim(-.6, n - .1)
    ax.set_title(title, fontsize=fs + 1, color=NAVY, weight='bold', loc='left')
    for sp in ('top', 'right'): ax.spines[sp].set_visible(False)
    fig_.savefig(path, dpi=130, bbox_inches='tight'); plt.close(fig_)

def paint(ax, area, rows, valf, bands, labf=None, lsize=5.2, only_nonzero=False):
    g = mb.geo(); cen, xs, ys = mb.draw(ax, area)
    cnt = collections.Counter()
    for di, teh, name, rings in g['uc']:
        dn = mb.D5[di]
        if area != 'ALL' and dn != area: continue
        r = rows.get((dn, nm(name))); col = '#C9CFCE'; b = None
        if r is not None:
            v = valf(r)
            if v is not None:
                for k, (lim, c, _l) in enumerate(bands):
                    if lim is None or v <= lim: col = c; b = k; break
        cnt[b] += 1
        for ring in rings: ax.add_patch(Polygon([(x * mb.K, y) for x, y in ring], closed=True, fc=col, ec='#4B5B58', lw=0.5, zorder=2))
        if labf and area != 'ALL' and r is not None:
            tx = labf(r)
            if tx and (not only_nonzero or (valf(r) or 0) > 0):
                c = cen[(dn, nm(name))]; ax.text(c[0], c[1], tx, ha='center', va='center', fontsize=lsize, weight='bold', color='#1B1B2B', zorder=5, path_effects=HAL)
    if xs: ax.set_xlim(min(xs) - .01, max(xs) + .01); ax.set_ylim(min(ys) - .01, max(ys) + .01)
    ax.set_aspect('equal'); ax.axis('off'); return cnt

def legend_txt(bands, cnt, counts=True):
    return '    '.join(f'●  {l}' + (f': {cnt.get(k, 0)}' if counts else '') for k, (_a, c, l) in enumerate(bands))

def ucmap(area, valf, bands, path, labf=None, size=(7.2, 4.8), counts=True, lsize=5.2, rows=None, only_nonzero=False):
    rows = rows or {(r['d'], nm(r['u'])): r for r in UC if r['r'] == CUR}
    fig_, ax = plt.subplots(figsize=size); cnt = paint(ax, area, rows, valf, bands, labf, lsize, only_nonzero)
    items = [Patch(fc=c, ec='none', label=f'{l}' + (f': {cnt.get(k,0)}' if counts else '')) for k, (_a, c, l) in enumerate(bands)]
    ax.legend(handles=items, loc='lower center', bbox_to_anchor=(.5, -.07), ncol=len(items), fontsize=7.5, frameon=False, handlelength=.8, handletextpad=.3)
    fig_.savefig(path, dpi=140, bbox_inches='tight'); plt.close(fig_)
def ucmap2(area, specs, path, rows=None):
    rows = rows or {(r['d'], nm(r['u'])): r for r in UC if r['r'] == CUR}
    fig_, axs = plt.subplots(1, 2, figsize=(8.4, 3.6))
    for ax, (valf, bands, labf, ttl) in zip(axs, specs):
        cnt = paint(ax, area, rows, valf, bands, labf, 4.6, True)
        items = [Patch(fc=c, ec='none', label=l) for (_a, c, l) in bands]
        ax.legend(handles=items, loc='lower center', bbox_to_anchor=(.5, -.1), ncol=3, fontsize=6.5, frameon=False, handlelength=.8, handletextpad=.3)
        ax.set_title(ttl, fontsize=7, style='italic', color='#5F6B7A', y=-.2)
    fig_.savefig(path, dpi=140, bbox_inches='tight'); plt.close(fig_)

def trendchart(trend, path):
    fig_, ax = plt.subplots(figsize=(6.6, 2.7)); x = [t[0].replace(' 2026', '') for t in trend]
    for k, c, l in ((1, GRN, 'Coverage'), (3, '#5560C8', 'ICM recall'), (4, '#E67E22', 'FM seen')):
        ax.plot(x, [100 * t[k] if t[k] is not None else None for t in trend], '-o', color=c, ms=4, lw=1.6, label=l)
    ax.axhline(95, color='#999', ls=':', lw=.8); ax.set_ylabel('%', fontsize=8); ax.tick_params(labelsize=8)
    for sp in ('top', 'right'): ax.spines[sp].set_visible(False)
    ax.legend(loc='upper center', bbox_to_anchor=(.5, -.15), ncol=3, fontsize=8, frameon=False)
    fig_.savefig(path, dpi=130, bbox_inches='tight'); plt.close(fig_)

TEAML = {'female': 'Teams with a female member', 'adult': 'All members above 18 years', 'names': 'Names match the micro plan', 'trained': 'Members trained', 'vvm': 'OPV vial VVM valid', 'dry': 'OPV vial dry', 'intact': 'OPV vial intact', 'recap': 'OPV vial properly recapped', 'sheet': 'Tally sheet accurate', 'rmiss': 'Missed children recorded', 'map': 'Map available', 'work': 'Workload as planned', 'marker': 'Marker used', 'qmark': 'Quality marker', 'cfm': 'Child finger-marked', 'away': 'Child away from home revisit noted', 'doses': 'Vaccinated children match doses', 'proc': 'Proper vaccination process'}
AICL = D['mtl']['aic']
def names_of(rows, key):
    c = [x for x in rows if key in x['i']]
    return len(c), sorted({T(x['u']) for x in c})

def build2(area):
    dists = DIST if area == 'ALL' else [area]
    short = 'Kohat Division' if area == 'ALL' else T(area)
    fname = short + '-Final-Report-' + CUR + '.docx'
    sel = lambda rows, key='d': [r for r in rows if r[key] in dists]
    uc = sel([r for r in UC if r['r'] == CUR]); ucr = {(r['d'], nm(r['u'])): r for r in uc}
    units = dists if area == 'ALL' else sorted({r['T'] for r in uc})
    ukey = (lambda r: r['d']) if area == 'ALL' else (lambda r: r['T'])
    ikey = (lambda x: x['d']) if area == 'ALL' else (lambda x: (x['t'] or '').upper())
    UH = 'District' if area == 'ALL' else 'Tehsil'; TOT = 'Division total' if area == 'ALL' else 'District total'
    tg, cv, rm, cm, sm, sdc = (S(uc, k) for k in ('tg', 'cv', 'rm', 'cm', 'sm', 'sdc'))
    cov = dv(cv, tg); sdp = dv(sdc, rm)
    icm = sel([x for x in D['icm'] if x['r'] == CUR])
    seen, vac, ts, fm = S(icm, 'seen'), S(icm, 'vac'), S(icm, 'ts'), S(icm, 'fm')
    recall = dv(vac, seen); fmr = dv(fm, ts); nt = S(uc, 'nt'); tv = S(uc, 'tv'); nma = S(uc, 'ma'); npa = S(uc, 'pa')
    ia = sel([x for x in D['icai'] if x['r'] == CUR]); it = sel([x for x in D['icti'] if x['r'] == CUR])
    icma = sel([x for x in D['icma'] if x['r'] == CUR])
    mtr = collections.defaultdict(lambda: [0, 0])
    for x in sel([x for x in D['mt'] if x['r'] == CUR]):
        mtr[(x['s'], x['i'])][0] += x['n']; mtr[(x['s'], x['i'])][1] += x['m']
    aic_n = mtr[('aic', 'name')][1]; team_n = mtr[('team', 'adult')][1]
    tr_ = lambda k, s_: (100 * mtr[(s_, k)][0] / mtr[(s_, k)][1]) if mtr[(s_, k)][1] else None
    below95 = [r for r in uc if r['cov'] is not None and r['cov'] < .95]
    rcu_ = [r for r in uc if r.get('rc') is not None]; rc90 = sorted([r for r in rcu_ if r['rc'] < .90], key=lambda r: r['rc'])
    rk = {r['k']: risk2(r) for r in uc}
    # readiness
    rdy = sel([x for x in D['rdy'] if x['r'] == CUR])
    RIND = [("dpec", "DPEC held in time", "Coordination"), ("dc", "DC attended", "Coordination"), ("dho", "DHO attended", "Coordination"), ("must", "Must members attended", "Coordination"), ("ucmo", "UCMO present", "UC level"), ("ucsec", "UC secretary present", "UC level"), ("aic", "AICs trained", "Preparedness"), ("team", "Teams trained", "Preparedness"), ("fv", "Micro plan field validated by UC staff", "Preparedness"), ("adult", "Team members all above 18 years", "Team composition"), ("local", "Teams with local members", "Team composition"), ("govt", "Teams with a government accountable member", "Team composition"), ("female", "Teams with female members", "Team composition")]
    BM = {'govt': 80, 'female': 80, 'local': 80}; rd = []
    for k, l, g in RIND:
        j = D['rdyk'].index(k); v = [x['v'][j] for x in rdy if x['v'][j] is not None]
        rd.append((g, l, BM.get(k, 100), sum(v) / len(v) if v else None))
    rd_bad = [x for x in rd if x[3] is not None and x[3] < x[2] - 1e-9]
    mpq = sel([x for x in D['mpq'] if x['r'] == CUR]); mpn = sel([x for x in D['mpqn'] if x['r'] == CUR])
    prof = sel([x for x in D['prof'] if x['r'] == CUR])
    tt = [x for x in D['tt'] if x['r'] == CUR and x['src'] == 'raw' and x['D'] in dists]
    trend = []
    for rnd in ORDER:
        u2 = sel([r for r in UC if r['r'] == rnd]); i2 = sel([x for x in D['icm'] if x['r'] == rnd])
        if u2 and S(u2, 'tg'): trend.append((rnd, dv(S(u2, 'cv'), S(u2, 'tg')), S(u2, 'sm'), dv(S(i2, 'vac'), S(i2, 'seen')), dv(S(i2, 'fm'), S(i2, 'ts'))))
    afp = sel([x for x in D['afp'] if x['r'] == CUR]); afpd = [sum((x['a'][j] or 0) for x in afp) for j in range(6)]
    gen = lambda n: f'{OUT}/{area}_{n}.png'

    doc = Document(); sec = doc.sections[0]; sec.left_margin = sec.right_margin = Cm(1.9); sec.top_margin = Cm(1.8); sec.bottom_margin = Cm(1.6)
    st = doc.styles['Normal']; st.font.name = 'Calibri'; st.font.size = Pt(10)
    P(doc, 'GOVERNMENT OF KHYBER PAKHTUNKHWA · POLIO ERADICATION PROGRAMME', True, size=9, color=GREY, after=10)
    t = doc.add_paragraph(); r = t.add_run(f'{short} · {SHORT}'); r.bold = True; r.font.size = Pt(26); r.font.color.rgb = TEAL
    P(doc, 'Final Campaign Report · pre-campaign, intra-campaign and post-campaign activities', True, size=14, color=MIDC, after=2)
    P(doc, 'Prepared from the Kohat Division SIA Dashboard on 17 December 2026.', italic=True, size=9, color=GREY, after=8)

    # 1
    H(doc, '1. Executive summary')
    ok = lambda c: GRN if c else '#E67E22'
    tiles(doc, [(f0(tg), 'Target', PUR), (f0(cv), 'Children covered', MID), (pc(cov), 'Coverage %', ok(cov and cov >= .95)), (pc(recall), 'ICM recall %', ok(recall and recall >= .90)), (pc(sdp), 'Same-day missed coverage %', ok(sdp and sdp >= .40))])
    mets = lambda c: 'met' if c else 'did not meet'
    P(doc, f'In {short}, {SHORT} reached {f0(cv)} of the {f0(tg)} children targeted, a coverage of {pc(cov)} against the 95% benchmark.')
    P(doc, f'Teams recorded {f0(rm)} missed children. Same-day missed coverage was {pc(sdp)} against a 40% benchmark; in all, {f0(cm)} were covered by the end of the campaign and {f0(sm)} remained missed after catch-up (final still missed).')
    P(doc, f'Intra-Campaign Monitoring (ICM) checked {f0(seen)} children and found a recall of {pc(recall)} (benchmark 90%) and a finger-mark seen rate of {pc(fmr)}.')
    P(doc, f'{f0(aic_n)} AICs and {f0(team_n)} teams were monitored for the supervision and vaccination process.')
    P(doc, f'Headline: coverage ({pc(cov)}) {mets(cov>=.95)} the 95% benchmark; ICM recall ({pc(recall)}) {mets(recall>=.90)} the 90% benchmark.')
    gap_ok = cov >= .95 and recall >= .90
    box(doc, 'Leadership takeaway: ' + ('Reported reach and independent verification agree: the quality gaps that remain are specific and fixable.' if gap_ok else 'Reach is the platform, but verified quality is the next objective: the gaps below should trigger corrective action, not just be recorded.'), 'FDF0E1')
    kf = [(cov >= .95, f'Coverage {pc(cov)} is {"at or above" if cov>=.95 else "below"} the 95% benchmark.'),
          (sdp >= .40, f'Same-day missed coverage is {pc(sdp)} (benchmark 40%).'),
          (recall >= .90, f'ICM recall is {pc(recall)} (benchmark 90%).'),
          (fmr >= .90, f'Finger-mark seen is {pc(fmr)} (benchmark 90%).'),
          (nt == 0, f'{f0(nt)} children were found in houses missed by teams (NT houses).'),
          (tv == 0, f'{f0(tv)} children were found in houses the team visited but missed (Team Visited But Missed the Child: TVBMC) by the ICM monitors.'),
          (nma + npa == 0, f'Monitors identified {f0(nma)} missed and {f0(npa)} poorly covered area(s).')]
    H(doc, 'Key findings', 2)
    for okk, tx in kf:
        p = doc.add_paragraph(); r1 = p.add_run('✓  ' if okk else '✗  '); r1.bold = True; r1.font.color.rgb = RGBColor(0x1E, 0x84, 0x49) if okk else RGBColor(0xC0, 0x39, 0x2B)
        r2 = p.add_run(tx); r2.font.size = Pt(10); p.paragraph_format.space_after = Pt(1); p.paragraph_format.left_indent = Cm(.6)
    nm_ = sum(1 for k in kf if k[0]); ql = len(kf) - nm_

    # 2
    H(doc, '2. Campaign profile')
    P(doc, f'{SHORT} planned the following workload in {short}.')
    rows = []
    for u in units:
        uu = [r for r in uc if ukey(r) == u]; pp = [p for p in prof if ikey(p) == u]
        rows.append((T(u), len(uu), f0(S(uu, 'tg')), f0(S(pp, 'aic')), f0(S(pp, 'mob')), f0(S(pp, 'tr')), f0(S(pp, 'fix'))))
    rows.append((short, len(uc), f0(tg), f0(S(prof, 'aic')), f0(S(prof, 'mob')), f0(S(prof, 'tr')), f0(S(prof, 'fix'))))
    tbl(doc, [UH, 'UCs', 'Target (under 5 years children)', 'AICs', 'Mobile teams', 'Transit teams', 'Fixed teams'], rows, hl=True)

    # 3
    H(doc, '3. Pre-campaign activities'); H(doc, '3.1 Readiness (NEAP)', 2)
    P(doc, f'Of {len(rd)} readiness indicators reviewed, {len(rd)-len(rd_bad)} met their benchmark and {len(rd_bad)} did not.')
    if rd_bad:
        bpara(doc, 'Indicators below benchmark:')
        for g, l, b, v in sorted(rd_bad, key=lambda x: x[3]): B(doc, f'{l}: {v:.1f}% against a benchmark of {b}%.')
    tbl(doc, ['Group', 'Indicator', 'Benchmark', short], [(g, l, f'{b}%', '–' if v is None else f'{v:.1f}%') for g, l, b, v in rd], num_from=2, size=8)
    H(doc, '3.2 Micro-plan quality assessment (MPQA)', 2)
    sc = [x['mp'] for x in mpq if x.get('mp') is not None]
    if sc:
        pas = sum(1 for v in sc if v >= 90); itm = sum(1 for v in sc if 70 <= v < 90); fl = sum(1 for v in sc if v < 70); planned = len(sc) + len(mpn)
        P(doc, f'{len(sc)} of {planned} planned MPQA assessments were completed; {pas} passed (90 or above), {itm} were intermediate (70 to 89) and {fl} failed. Average overall score was {sum(sc)/len(sc):.1f}.')
        av = lambda q, k: (sum(x[k] for x in q if x.get(k) is not None) / max(1, sum(1 for x in q if x.get(k) is not None))) if any(x.get(k) is not None for x in q) else None
        rows = []
        for u in units + [None]:
            q = [x for x in mpq if x.get('mp') is not None and (u is None or ikey(x) == u)]; qn = [x for x in mpn if (u is None or ikey(x) == u)]
            p_ = sum(1 for x in q if x['mp'] >= 90)
            rows.append((T(u) if u else short, len(q) + len(qn), len(q), p_, sum(1 for x in q if 70 <= x['mp'] < 90), sum(1 for x in q if x['mp'] < 70), pc(dv(p_, len(q)), 0), f"{av(q,'ds'):.1f}" if q else '–', f"{av(q,'fv'):.1f}" if q else '–', f"{av(q,'mp'):.1f}" if q else '–'))
        tbl(doc, [UH.upper(), 'MPQA PLANNED', 'MPQA COMPLETED', 'PASSED (90+)', 'INTERMEDIATE (70 TO 89)', 'FAILED (BELOW 70)', 'PASS %', 'AVG DESK REVIEW %', 'AVG FIELD VALIDATION %', 'AVG OVERALL %'], rows, size=7, hl=True)
        iss = collections.Counter()
        for x in mpq:
            for j, v in enumerate(x.get('s') or []):
                if v is not None and v < 70: iss[j] += 1
        if iss:
            bpara(doc, 'Main micro-plan issues identified')
            for j, c in iss.most_common(5): B(doc, f"{D['mpqi'][j]['l']} ({c} of {len(sc)} UCs assessed)")
    else: P(doc, 'No MPQA assessments were recorded for this campaign.')
    H(doc, '3.3 Training of teams', 2)
    if tt:
        ses, exp, pa, fe = S(tt, 's'), S(tt, 'exp'), S(tt, 'pa'), S(tt, 'fe')
        P(doc, f'{f0(ses)} training sessions were monitored; {f0(pa)} of {f0(exp)} expected participants attended ({pc(dv(pa,exp))}), and women were {pc(dv(fe,pa))} of attendees.')
        wi = []
        for x in D['ttind']:
            v = [(r_['i'].get(x['k']), r_['s']) for r_ in tt if r_['i'].get(x['k']) is not None]
            if v: wi.append((sum(a * b for a, b in v) / sum(b for a, b in v), x['l'], x['g']))
        bad = sorted([w for w in wi if w[0] < 90 and not w[2].startswith('Stalls')])
        if bad:
            bpara(doc, 'Training indicators below 90% of monitored sessions:')
            for v, l, g in bad[:6]: B(doc, f'{l}: {v:.1f}%')
        rows = []
        for u in units:
            q = [x for x in tt if (x['D'] if area == 'ALL' else (x['T'] or '').upper()) == u]
            if q: rows.append((T(u), S(q, 's'), S(q, 'exp'), S(q, 'pa'), pc(dv(S(q, 'pa'), S(q, 'exp'))), S(q, 'fe'), pc(dv(S(q, 'fe'), S(q, 'pa'))), S(q, 'nw')))
        rows.append((short + ('' if area == 'ALL' else ' (district)'), ses, exp, pa, pc(dv(pa, exp)), fe, pc(dv(fe, pa)), S(tt, 'nw')))
        tbl(doc, [UH, 'Sessions', 'Expected', 'Attended', 'Attended %', 'Female', 'Female %', 'New'], rows, hl=True)
    else: P(doc, 'No team training sessions were monitored.')
    bad_tr = sorted([w for w in (wi if tt else []) if w[0] < 90 and not w[2].startswith('Stalls')]) if tt else []

    # 4
    H(doc, '4. Intra-campaign activities'); H(doc, '4.1 Coverage against the target', 2)
    P(doc, f'{SHORT} covered {f0(cv)} of {f0(tg)} target children ({pc(cov)}). ' + ', '.join(f'{T(u)} {100*dv(S([r for r in uc if ukey(r)==u],"cv"),S([r for r in uc if ukey(r)==u],"tg")):.0f}%' for u in units) + '.')
    uvals = [100 * dv(S([r for r in uc if ukey(r) == u], 'cv'), S([r for r in uc if ukey(r) == u], 'tg')) for u in units]
    hbar([T(u) for u in units] + [TOT], uvals + [100 * cov], 95, f'Coverage by {UH.lower()} (%)', gen('cov_bar'), thrlabel='benchmark 95%'); fig(doc, gen('cov_bar'), 14)
    bpara(doc, f'Household coverage by {UH.lower()}, with the share of UCs below the 95% benchmark (UCs below 95% / total UCs reported):')
    rows = []
    for u in units:
        uu = [r for r in uc if ukey(r) == u]; b = sum(1 for r in uu if r['cov'] is not None and r['cov'] < .95)
        rows.append((T(u), pc(dv(S(uu, 'cv'), S(uu, 'tg'))), b, len(uu), f'{b}/{len(uu)} ({100*b/len(uu):.1f}%)'))
    rows.append((TOT, pc(cov), len(below95), len(uc), f'{len(below95)}/{len(uc)} ({100*len(below95)/len(uc):.1f}%)'))
    tbl(doc, [UH, 'HH coverage %', 'UCs below 95%', 'Total UCs reported', '% of UCs below 95%'], rows, hl=True)
    bands = [(.90 - 1e-9, MRED, 'Below 90%'), (.95 - 1e-9, MORG, '90 to 94%'), (None, MGRN, '95% or more')][::-1]
    bnd = [(None, MGRN, '95% or more'), (.95 - 1e-9, MORG, '90 to 94%'), (.90 - 1e-9, MRED, 'Below 90%')]
    # bands are tested in ascending order, so supply them ascending for painting and reorder only the legend
    asc = [(.90 - 1e-9, MRED, 'Below 90%'), (.95 - 1e-9, MORG, '90 to 94%'), (None, MGRN, '95% or more')]
    def ucm(valf, asc_, path, labf, cap_, **k):
        ucmap(area, valf, asc_[::-1] if False else asc_, path, labf, **k); fig(doc, path, 12 if area != 'ALL' else 12); cap(doc, cap_)
    ucm(lambda r: r['cov'], asc, gen('m_cov'), lambda r: f"{T(r['u']).upper()}\n{100*r['cov']:.0f}" if r['cov'] is not None else None, f'Household coverage by UC, {SHORT}')

    H(doc, '4.2 Missed children and same-day catch-up', 2)
    rn, rr, stna, stref = S(uc, 'rn'), S(uc, 'rr'), S(uc, 'stna'), S(uc, 'stref')
    P(doc, f'Teams recorded {f0(rm)} missed children ({f0(rn)} away or not available, {f0(rr)} refusals). {f0(cm)} were covered by the end of the campaign (same-day missed coverage {pc(sdp)}) and {f0(sm)} remained missed after catch-up (final still missed) ({f0(stna)} not available, {f0(stref)} refusals).')
    P(doc, 'Still missed by ' + UH.lower() + ': ' + ', '.join(f'{T(u)} {f0(S([r for r in uc if ukey(r)==u],"sm"))}' for u in units) + '.')
    bpara(doc, f'Same-day missed coverage by {UH.lower()}, with the share of UCs below the 40% benchmark (UCs below 40% / total UCs reported):')
    lowsd = [r for r in uc if r['rm'] and r.get('sd') is not None and r['sd'] < .40]
    rows = []
    for u in units:
        uu = [r for r in uc if ukey(r) == u]; b = sum(1 for r in uu if r['rm'] and r.get('sd') is not None and r['sd'] < .40)
        rows.append((T(u), pc(dv(S(uu, 'sdc'), S(uu, 'rm')), 0), b, len(uu), f'{b}/{len(uu)} ({100*b/len(uu):.1f}%)'))
    rows.append((TOT, pc(sdp), len(lowsd), len(uc), f'{len(lowsd)}/{len(uc)} ({100*len(lowsd)/len(uc):.1f}%)'))
    tbl(doc, [UH, 'Same-day missed coverage %', 'UCs below 40%', 'Total UCs', '% of UCs below 40%'], rows, hl=True)
    asc2 = [(.40 - 1e-9, MRED, 'Below 40%'), (.50 - 1e-9, MORG, '40 to 49%'), (None, MGRN, '50% or more')]
    ucm(lambda r: r.get('sd') if r['rm'] else None, asc2, gen('m_sd'), lambda r: f"{T(r['u']).upper()}\n{100*r['sd']:.0f}" if r['rm'] and r.get('sd') is not None else None, f'Same-day missed coverage by UC, {SHORT}')
    ref = sorted([r for r in uc if (r.get('stref') or 0) > 0], key=lambda r: (-r['stref'], r['u']))[:5]
    if ref:
        bpara(doc, 'UCs with the most children still refusing:')
        tbl(doc, [UH, 'UC', 'Still refusals', 'Share of area', '% of recorded'], [(T(r['d'] if area == 'ALL' else r['T']), T(r['u']), f0(r['stref']), pc(dv(r['stref'], stref), 0), pc(dv(r['stref'], r['rr']), 0)) for r in ref], num_from=2)
    H(doc, '4.3 Benchmark score', 2)
    v3, v4 = dv(sm, tg), dv(sm, rm)
    P(doc, f'Against the four coverage benchmarks, the {TOT.lower()} met {sum([cov>=.95,sdp>=.40,v3<=.0075,v4<=.05])}/4. Coverage {pc(cov)}, same-day missed coverage {pc(sdp,0)}, still missed against target {pc(v3,2)} and still missed against recorded {pc(v4)}.')
    rows = []
    for u in units + [None]:
        uu = uc if u is None else [r for r in uc if ukey(r) == u]; a, b_, c_, d_ = dv(S(uu, 'cv'), S(uu, 'tg')), dv(S(uu, 'sdc'), S(uu, 'rm')), dv(S(uu, 'sm'), S(uu, 'tg')), dv(S(uu, 'sm'), S(uu, 'rm'))
        met = sum([a >= .95, b_ >= .40, c_ <= .0075, d_ <= .05]); need = max(0, math.ceil(.95 * S(uu, 'tg') - S(uu, 'cv')))
        rows.append((T(u) if u else (TOT if area == 'ALL' else short + ' district total'), pc(a), pc(b_, 0), pc(c_, 2), pc(d_), f'{met}/4', f0(need)))
    tbl(doc, [UH.upper(), 'COVERAGE ≥ 95%', 'SAME-DAY ≥ 40%', 'STILL VS TARGET ≤ 0.75%', 'STILL VS RECORDED ≤ 5%', 'MET', 'CHILDREN NEEDED TO REACH 95%'], rows, size=8, hl=True)
    H(doc, '4.4 Intra-Campaign Monitoring (ICM)', 2)
    P(doc, f'Monitors visited {f0(S(icm,"cl"))} clusters and checked {f0(seen)} children. Recall was {pc(recall)} and finger-mark seen {pc(fmr)}.')
    rv = [100 * dv(S([x for x in icm if ikey(x) == u], 'vac'), S([x for x in icm if ikey(x) == u], 'seen')) for u in units]
    hbar([T(u) for u in units] + ['Total'], rv + [100 * recall], 90, f'ICM recall by {UH.lower()} (%)', gen('icm_bar'), thrlabel='benchmark 90%'); fig(doc, gen('icm_bar'), 14)
    bpara(doc, f'ICM recall by {UH.lower()}, with the share of ICM-monitored UCs below the 90% benchmark (UCs below 90% / total UCs monitored):')
    rows = []
    for u in units:
        q = [x for x in icm if ikey(x) == u]; uu = [r for r in rcu_ if ukey(r) == u]; b = sum(1 for r in uu if r['rc'] < .90)
        rows.append((T(u), pc(dv(S(q, 'vac'), S(q, 'seen'))), b, len(uu), f'{b}/{len(uu)} ({100*b/len(uu):.1f}%)' if uu else '–'))
    rows.append((TOT, pc(recall), len(rc90), len(rcu_), f'{len(rc90)}/{len(rcu_)} ({100*len(rc90)/len(rcu_):.1f}%)'))
    tbl(doc, [UH, 'ICM recall %', 'UCs below 90%', 'Total UCs', '% of UCs below'], rows, hl=True)
    if rc90: P(doc, f'{len(rc90)} UC(s) had recall below 90%: ' + ', '.join(T(r['u']) for r in rc90) + '.')
    asc3 = [(.85 - 1e-9, MRED, 'Below 85%'), (.90 - 1e-9, MORG, '85 to 89%'), (None, MGRN, '90% or more')]
    ucm(lambda r: r.get('rc'), asc3, gen('m_icm'), lambda r: f"{T(r['u']).upper()}\n{100*r['rc']:.0f}" if r.get('rc') is not None else None, f'ICM recall by UC, {SHORT}')
    H(doc, 'Missed children found by Intra-Campaign Monitoring', 3)
    note(doc, 'Abbreviations: NT = house not visited by the team; TVBMC = Team Visited But Missed the Child.')
    P(doc, f'{f0(seen-vac)} missed children were found in monitored clusters; {f0(nt)} were in houses the team did not visit (NT houses) and {f0(tv)} were Team Visited But Missed the Child (TVBMC).')
    bn = lambda lo, hi: [(0, MGRN, 'None'), (lo, MORG, f'{lo} to {hi}' if hi - lo else f'{lo}'), (None, MRED, f'{hi+1} or more')]
    lab = lambda key: (lambda r: f"{T(r['u']).upper()}\n{r[key]:.0f}" if (r.get(key) or 0) > 0 else None)
    ucmap2(area, [(lambda r: r.get('nt') or 0, bn(2, 2) if False else [(0, MGRN, 'None'), (2, MORG, '1 to 2'), (None, MRED, '3 or more')], lab('nt'), 'Children in NT houses, spotted by UC'), (lambda r: r.get('tv') or 0, [(0, MGRN, 'None'), (4, MORG, '1 to 4'), (None, MRED, '5 or more')], lab('tv'), 'TVBMC children, spotted by UC')], gen('m_nttv')); fig(doc, gen('m_nttv'), 15)
    lst = lambda key: ', '.join(f"{T(r['u'])} ({f0(r[key])})" for r in sorted([r for r in uc if (r.get(key) or 0) > 0], key=lambda r: -r[key]))
    ntn = sum(1 for r in uc if (r.get('nt') or 0) > 0); tvn = sum(1 for r in uc if (r.get('tv') or 0) > 0)
    P(doc, f'NT houses were identified in {ntn} UC(s) (children in NT houses in brackets): {lst("nt")}.' if ntn else 'No NT houses were identified.')
    P(doc, f'TVBMC children were identified in {tvn} UC(s) (TVBMC children in brackets): {lst("tv")}.' if tvn else 'No TVBMC children were identified.')
    bpara(doc, f'Areas: {f0(nma)} missed and {f0(npa)} poorly covered area(s) were identified.')
    ucmap2(area, [(lambda r: r.get('ma') or 0, [(0, MGRN, 'None'), (1, MORG, '1'), (None, MRED, '2 or more')], lab('ma'), 'Missed areas, spotted by UC'), (lambda r: r.get('pa') or 0, [(0, MGRN, 'None'), (1, MORG, '1'), (None, MRED, '2 or more')], lab('pa'), 'Poorly covered areas, spotted by UC')], gen('m_area')); fig(doc, gen('m_area'), 15)
    man = sum(1 for r in uc if (r.get('ma') or 0) > 0); pan = sum(1 for r in uc if (r.get('pa') or 0) > 0)
    P(doc, f'Missed areas were found in ({man} UCs; number in brackets): {lst("ma")}.' if man else 'No missed areas were identified.')
    P(doc, f'Poorly covered areas were found in ({pan} UCs; number in brackets): {lst("pa")}.' if pan else 'No poorly covered areas were identified.')
    ttl_a, mon_a = S(icma, 'tot'), S(icma, 'mon')
    if ttl_a: P(doc, f'ICM covered {pc(dv(mon_a, ttl_a))} of the areas (AICs) in the NEAP file; {f0(ttl_a-mon_a)} areas were not monitored.')

    H(doc, '4.5 Process monitoring: AICs and teams', 2)
    ak = [k for k in ['carrier', 'vials', 'marker', 'cold', 'mp', 'name', 'form', 'sup', 'ipc'] if mtr[('aic', k)][1]]
    av_ = [tr_(k, 'aic') for k in ak]
    if ak: hbar([AICL[k] for k in ak], av_, 95, f'AIC monitoring: indicators, % ({"district" if area!="ALL" else "division"} total)', gen('aic_bar'), thrlabel='benchmark 95%'); fig(doc, gen('aic_bar'), 14)
    ab = [(AICL[k], v) for k, v in zip(ak, av_) if v < 95]
    P(doc, 'Indicators below 95%: ' + '; '.join(f'{l} {v:.1f}%' for l, v in ab) + '.' if ab else 'All AIC indicators were at or above 95%.')
    P(doc, f'{f0(aic_n)} AICs were monitored.')
    for key, lbl in [('form', 'AICs not filling the supervisory form'), ('fm', 'AICs without finger markers'), ('mp', 'AICs without micro plan copy'), ('carrier', 'AICs without vaccine carrier'), ('vials', 'AICs without OPV vials'), ('cold', 'AICs without cold chain maintained')]:
        n, nms = names_of(ia, key)
        if n: P(doc, f'{lbl} ({n}): ' + ', '.join(nms) + '.')
    tk = [k for k in ['female', 'adult', 'names', 'trained', 'vvm', 'dry', 'intact', 'recap', 'sheet', 'rmiss', 'map', 'work', 'marker', 'qmark', 'cfm', 'away', 'doses', 'proc'] if mtr[('team', k)][1]]
    tv_ = [tr_(k, 'team') for k in tk]
    if tk: hbar([TEAML[k] for k in tk], tv_, 95, f'Team monitoring: indicators, % ({"district" if area!="ALL" else "division"} total)', gen('team_bar'), thrlabel='benchmark 95%', fs=8.5); fig(doc, gen('team_bar'), 14)
    tb = [(TEAML[k], v) for k, v in zip(tk, tv_) if v < 95]
    P(doc, 'Indicators below 95%: ' + '; '.join(f'{l} {v:.1f}%' for l, v in tb) + '.' if tb else 'All team indicators were at or above 95%.')
    P(doc, f'{f0(team_n)} teams were monitored.')
    for key, lbl in [('away', 'Teams not asking about NA and sleeping children'), ('afp', 'Teams not inquiring about AFP and EI zero dose'), ('marker', 'Teams not using the marker'), ('cfm', 'Teams not finger-marking children'), ('rmiss', 'Teams not recording missed children'), ('sheet', 'Teams with an inaccurate tally sheet'), ('vacc', 'Teams not following the vaccination process')]:
        n, nms = names_of(it, key)
        if n: P(doc, f'{lbl} ({n}): ' + ', '.join(nms) + '.')
    H(doc, '4.6 AFP surveillance during the campaign', 2)
    P(doc, f'AFP cases reported by campaign day: Day 1: {afpd[0]}; Day 2: {afpd[1]}; Day 3: {afpd[2]}; Day 4 or later: {afpd[3]}; Catch-up day: {afpd[4]}; After catch-up: {afpd[5]}.')
    if area == 'ALL':
        byd = collections.Counter(); [byd.update({x['d']: sum((v or 0) for v in x['a'])}) for x in afp]
        P(doc, 'By district: ' + ', '.join(f'{T(k)} {v}' for k, v in sorted(byd.items())) + '.')

    # 5
    H(doc, '5. Post-campaign activities'); H(doc, '5.1 Lot Quality Assurance Sampling (LQAS)', 2)
    lq = [r for r in uc if r.get('lq')]
    if lq:
        P(doc, 'UCs that did not pass LQAS: ' + ', '.join(T(r['u']) for r in lq if r['lq'] != 'Pass') + '.')
    else: P(doc, f'LQAS results for {SHORT} were not yet available when this report was prepared. The risk assessment below therefore leaves out the LQAS indicator; this section will be updated when the results arrive.')
    H(doc, '5.2 Market survey', 2)
    P(doc, f'Market survey results for {SHORT} were not yet available when this report was prepared.')

    # 6
    H(doc, '6. Risk assessment')
    P(doc, f'Each UC is scored on the twelve campaign indicators; the map shows risk after {SHORT}.')
    rcat = collections.Counter(v[0] for v in rk.values() if v[0])
    rasc = [(0, MRED, f'High risk (below 60%)'), (1, MORG, 'Medium risk (60 to 79.9%)'), (2, MGRN, 'Low risk (80% or more)')]
    rrows = {(r['d'], nm(r['u'])): dict(r, _rk=rk[r['k']]) for r in uc}
    ucmap(area, lambda r: {'High': 0, 'Medium': 1, 'Low': 2}.get(r['_rk'][0]), rasc, gen('m_risk'), lambda r: f"{T(r['u']).upper()}\n{100*r['_rk'][1]:.0f}%" if r['_rk'][1] is not None else None, rows=rrows, counts=False, size=(7.2, 4.8)); fig(doc, gen('m_risk'), 12); cap(doc, f'UC risk map, {SHORT}')
    P(doc, f"{rcat.get('High',0)} UC(s) were at high risk, {rcat.get('Medium',0)} at medium risk and {rcat.get('Low',0)} at low risk." + (' High-risk UCs: ' + ', '.join(T(r['u']) for r in uc if rk[r['k']][0] == 'High') + '.' if rcat.get('High') else ''))
    H(doc, '4.7 Triangulation', 2)
    stt = lambda a, b: 'Met' if a >= b else 'Not met'
    tbl(doc, ['Source', 'Result', 'Benchmark', 'Status'], [('Administrative coverage', pc(cov), '95%', stt(cov, .95)), ('Missed children covered the same day', pc(sdp), '40%', stt(sdp, .40)), ('ICM recall (caregiver recall)', pc(recall), '90%', stt(recall, .90)), ('ICM finger-mark seen', pc(fmr), '90%', stt(fmr, .90))], num_from=1)
    P(doc, 'Administrative coverage and independent monitoring point in the same direction.' if (cov >= .95) == (recall >= .90) else ('Administrative coverage meets the benchmark, but independent monitoring does not confirm it at the same level; verify quality in the weak UCs.' if cov >= .95 else 'Independent monitoring is stronger than the administrative coverage; review the reporting.'))

    # 7
    H(doc, '7. Tehsil performance snapshots' if area != 'ALL' else '7. District performance snapshots'); H(doc, '7.1 Coverage', 2)
    rows = []
    for u in units + [None]:
        uu = uc if u is None else [r for r in uc if ukey(r) == u]
        rows.append((T(u) if u else TOT, pc(dv(S(uu, 'cv'), S(uu, 'tg'))), pc(dv(S(uu, 'sdc'), S(uu, 'rm')), 0 if u else 0), pc(dv(S(uu, 'sm'), S(uu, 'tg')), 2), pc(dv(S(uu, 'sm'), S(uu, 'rm')))))
    tbl(doc, [UH, 'HH coverage %', 'Same-day missed coverage %', 'Still missed against target', 'Still missed against recorded'], rows, hl=True)
    H(doc, '7.2 Intra-Campaign Monitoring (ICM)', 2)
    rows = []
    for u in units + [None]:
        q = icm if u is None else [x for x in icm if ikey(x) == u]; uu = uc if u is None else [r for r in uc if ukey(r) == u]
        rows.append((T(u) if u else TOT, pc(dv(S(q, 'vac'), S(q, 'seen'))), pc(dv(S(q, 'fm'), S(q, 'ts'))), f0(S(uu, 'nt')), f0(S(uu, 'tv'))))
    tbl(doc, [UH, 'ICM recall %', 'Finger-mark seen %', 'NTs reported', 'TVBMCs reported'], rows, hl=True)
    note(doc, 'NTs: children in houses the team did not visit. TVBMCs: Team Visited But Missed the Child.')
    H(doc, '7.3 Process indicators', 2)
    rows = []
    for u in units + [None]:
        a_ = sum(len(x['i']) for x in ia if u is None or ikey(x) == u); t_ = sum(len(x['i']) for x in it if u is None or ikey(x) == u)
        rows.append((T(u) if u else TOT, a_, t_, a_ + t_))
    tbl(doc, [UH, 'Issues reported in AIC monitoring', 'Issues reported in team monitoring', 'Total issues'], rows, hl=True)
    note(doc, 'Each issue is one AIC or team found without a required item or practice (for example no vaccine carrier, no marker or an inaccurate tally sheet); one AIC or team can be counted under more than one issue.')
    for u in units:
        uu = [r for r in uc if ukey(r) == u]; q = [x for x in icm if ikey(x) == u]; c = dv(S(uu, 'cv'), S(uu, 'tg')); sd_ = dv(S(uu, 'sdc'), S(uu, 'rm')); rcu = dv(S(q, 'vac'), S(q, 'seen'))
        b95 = [r for r in uu if r['cov'] is not None and r['cov'] < .95]
        P(doc, T(u), True, color=TEAL, size=11, after=2)
        B(doc, f'Coverage {pc(c)} ({"at or above" if c>=.95 else "below"} the 95% benchmark); {len(b95)} of {len(uu)} UCs were below 95%.')
        B(doc, f'{pc(sd_,0)} of recorded missed children were covered on the same day (benchmark 40%).')
        B(doc, f'{f0(S(uu,"sm"))} children remained missed after catch-up.')
        B(doc, f'ICM recall {pc(rcu)}, finger-mark seen {pc(dv(S(q,"fm"),S(q,"ts")))}.')
        gaps = [x for x, f in (('coverage', c < .95), ('same-day catch-up', sd_ < .40), ('verified recall', rcu is not None and rcu < .90)) if f]
        box(doc, f'{T(u)} priority: ' + ('close the gaps in ' + ', '.join(gaps) + '.' if gaps else 'sustain the current performance and keep verifying it.'))
    H(doc, 'Trend across campaigns', 2)
    tbl(doc, ['Campaign', 'Coverage %', 'Still missed', 'ICM recall %', 'FM seen %'], [(r[0].replace(' 2026', ''), pc(r[1]), f0(r[2]), pc(r[3]), pc(r[4])) for r in trend], hl=True)
    trendchart(trend, gen('trend')); fig(doc, gen('trend'), 13)
    if len(trend) >= 2:
        a, b = trend[-2], trend[-1]; d_ = 100 * (b[1] - a[1])
        P(doc, f'Coverage {"rose" if d_>=0 else "fell"} by {abs(d_):.1f} percentage points compared with {a[0].replace(" 2026","")} ({pc(a[1])} to {pc(b[1])}). Still-missed children moved from {f0(a[2])} to {f0(b[2])}.')

    # 8
    H(doc, f'8. Critical findings and corrective actions by {UH.lower()}')
    rows = []
    for u in units:
        uu = [r for r in uc if ukey(r) == u]; q = [x for x in icm if ikey(x) == u]; c = dv(S(uu, 'cv'), S(uu, 'tg')); sd_ = dv(S(uu, 'sdc'), S(uu, 'rm')); rcu = dv(S(q, 'vac'), S(q, 'seen'))
        b95 = sorted([r for r in uu if r['cov'] is not None and r['cov'] < .95], key=lambda r: r['cov'])
        ev = f'Coverage {pc(c)} ({len(b95)} of {len(uu)} UCs below 95%); same-day missed coverage {pc(sd_,0)}; {f0(S(uu,"sm"))} still missed; ICM recall {pc(rcu)}; {f0(S(uu,"nt"))} children in NT houses; {f0(S(uu,"tv"))} TVBMC children.'
        act = []
        if b95: act.append(f"Cover {T(b95[0]['u'])} first, with extra teams and map-guided sweeps.")
        if rcu is not None and rcu < .90: act.append('Re-monitor and re-train teams in low-recall UCs.')
        if S(uu, 'nt'): act.append('Revisit NT houses and review team micro-plans.')
        if S(uu, 'tv'): act.append('Check tally and finger-marking accuracy.')
        rows.append((T(u), ev, ' '.join(act) or 'Sustain performance and supportive supervision.'))
    tbl(doc, [UH, 'Evidence from this campaign', 'Management response'], rows, widths=[3, 7.5, 6.5], num_from=9, size=8.5)
    bpara(doc, 'Cross-cutting findings')
    B(doc, 'AIC: ' + ('; '.join(f'{l} {v:.0f}%' for l, v in ab) if ab else 'all indicators at or above 95%') + '. Teams: ' + ('; '.join(f'{l} {v:.0f}%' for l, v in tb) if tb else 'all indicators at or above 95%') + '.')
    B(doc, f'ICM identified {f0(nma)} missed and {f0(npa)} poorly covered areas; revisit and assign each to a named supervisor.')

    # 9
    H(doc, '9. Priority actions before the next round')
    acts = []
    if rd_bad: acts.append('Close the readiness gaps before the next campaign: ' + '; '.join(l for g, l, b, v in rd_bad) + '.')
    if bad_tr: acts.append('Strengthen team training on: ' + '; '.join(l for v, l, g in bad_tr[:3]) + '.')
    if below95: acts.append(f'Cover the {len(below95)} UC(s) below 95% first (' + ', '.join(T(r['u']) for r in sorted(below95, key=lambda r: r['cov'])[:8]) + ').')
    na = sorted([r for r in uc if (r.get('stna') or 0) > 0], key=lambda r: -r['stna'])[:6]
    if na: acts.append('Revisit houses with children still NA in ' + ', '.join(T(r['u']) for r in na) + ' during catch-up.')
    if rc90: acts.append(f'Re-train and supervise teams in UCs with recall below 90% (' + ', '.join(T(r['u']) for r in rc90) + ').')
    if ntn: acts.append('Re-visit NT houses in ' + ', '.join(T(r['u']) for r in sorted([r for r in uc if (r.get('nt') or 0) > 0], key=lambda r: -r['nt'])) + ' and review team micro-plans there.')
    if tvn: acts.append('Check finger-marking and tally accuracy in TVBMC UCs (' + ', '.join(T(r['u']) for r in sorted([r for r in uc if (r.get('tv') or 0) > 0], key=lambda r: -r['tv'])) + ').')
    if ab: acts.append('Fix AIC gaps: ' + '; '.join(l for l, v in ab) + '.')
    if tb: acts.append('Fix team gaps through supportive supervision: ' + '; '.join(l for l, v in tb) + '.')
    acts.append(f'Review LQAS and market survey results for {SHORT} as soon as they are available and plan corrective vaccination in failed UCs.')
    tbl(doc, ['Priority', 'Action'], [(k + 1, a) for k, a in enumerate(acts)], widths=[1.8, 15.2], num_from=9)
    # 10
    H(doc, '10. Closing assessment')
    P(doc, f'{SHORT} in {short} met {nm_} of {len(kf)} headline checks. ' + ('Reach is a solid platform, but the monitoring evidence shows that verified quality has not yet been achieved uniformly.' if nm_ < len(kf) else 'Reach and verified quality agree.'))
    tiles(doc, [(pc(cov), 'Reach', PUR), (str(ql), 'Quality gaps', '#E67E22' if ql else GRN), (str(len(acts)), 'Actions', MID), ('Verify and close' if ql else 'Sustain', 'Direction', GRN)], 14)
    P(doc, 'Final message for leadership: converting reported reach into consistently verified, operationally sound quality is the objective for the next round.', True)
    H(doc, 'Annex: Monitoring-to-action framework', 2)
    P(doc, 'Monitoring is valuable only when a finding changes field action. Each signal should lead to a response, an owner and evidence of closure, reviewed at the next ERM.')
    tbl(doc, ['Monitoring signal', 'Interpretation', 'Required response'], [
        ('Team-missed child or house (NT)', 'Preventable operational miss', 'Same-day revisit; route-map and micro-plan review; training focus'),
        ('High NA or child-away', 'Timing and revisit problem', 'Timed revisit plan with supervisor verification'),
        ('Carrier handling or cold-chain gap', 'Practice weakness', 'Immediate on-job demonstration and re-check'),
        ('AIC without support logistics', 'Supervisory readiness failure', 'Equip before deployment; verify at morning start'),
        ('Low ICM recall despite high coverage', 'Quality concern behind reported coverage', 'Targeted sweep and independent remonitoring'),
        ('Abrupt refusal change', 'Possible improved disclosure or integrity signal', 'Household verification and refusal linelist review')], num_from=9)
    H(doc, 'Annex: Quality-improvement focus for the next round', 2)
    tbl(doc, ['Domain', 'This round', 'Next-round focus'], [
        ('Reach', f'Coverage {pc(cov)}', 'Protect access and catch-up gains'), ('Missed children', f'{f0(sm)} still missed', 'Household-specific revisit and conversion'),
        ('Verification', f'ICM recall {pc(recall)}', 'Targeted independent monitoring in weak UCs'), ('Team quality', f'{f0(nt)} NT children; {f0(tv)} TVBMC', 'On-job coaching; same-day corrections'),
        ('Supervision', 'AIC and team indicators reviewed', 'Logistics readiness and checklist discipline')], num_from=9)
    note(doc, 'Prepared from the Kohat Division SIA Dashboard data. Figures follow the benchmarks used on the dashboard.')
    doc.save(f'{OUT}/{area}_final_dec.docx')
    return fname, dict(cov=cov, n=len(uc), met=nm_)

if __name__ == '__main__':
    names = {}
    for a in (sys.argv[2:] or ['ALL'] + DIST):
        fn, k = build2(a); names[a] = fn; print(a, fn, k)
    json.dump(names, open(f'{OUT}/names.json', 'w'))
