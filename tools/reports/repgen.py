"""NID Dec 2026 final campaign report generator (Word). Usage: python3 repgen.py OUTDIR  -> OUTDIR/{AREA}_final_dec.docx"""
import sys, json, os, collections, math
sys.path.insert(0, '/home/claude/kohat-sia-dashboard/tools/dtf')
import matplotlib; matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import Polygon, Patch
import mapbase as mb
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

REPO = '/home/claude/kohat-sia-dashboard'
s = open(REPO + '/index.html').read(); i = s.index('const DATA=') + 11
D, _ = json.JSONDecoder().raw_decode(s[i:])
CUR = 'NID Dec 2026'; SHORT = 'NID Dec'
ORDER = ['NID Apr 2026', 'SNID May 2026', 'SNID Sep 2026', 'SNID Nov 2026', CUR]
DIST = ['HANGU', 'KARAK', 'KOHAT', 'KURRAM', 'ORAKZAI']
nm = lambda x: ''.join(c for c in x.lower() if c.isalnum())
T = lambda x: (x or '').title()
PUR = '2B2D6E'; MID = '5560C8'; TEAL = RGBColor(0x2B, 0x2D, 0x6E); MIDC = RGBColor(0x55, 0x60, 0xC8); GREY = RGBColor(0x5F, 0x6B, 0x7A)
OUT = sys.argv[1] if len(sys.argv) > 1 else '/tmp/repout'; os.makedirs(OUT, exist_ok=True)

def f0(v): return '–' if v is None else f'{v:,.0f}'
def pc(v, d=1): return '–' if v is None else f'{100*v:.{d}f}%'
def dv(a, b): return a / b if b else None
def S(rows, k): return sum((r.get(k) or 0) for r in rows)

# ---- per-UC enrichment (same logic as the dashboard) ----
mpm = {(x['r'], x['k']): x for x in D['mpq']}
mm = collections.defaultdict(dict)
for p in D['prof']:
    m = (p.get('sch') or 0) + (p.get('fxm') or 0) + (p.get('trm') or 0); t = (p.get('hh') or 0) + m
    mm[p['r']][p['k']] = m / t if t else None
UC = D['uc']
for r in UC:
    r['cov'] = dv(r['cv'], r['tg']) if r.get('tg') and r.get('cv') is not None else None
    if r.get('mp') is None:
        x = mpm.get((r['r'], r['k']))
        if x and x.get('mp') is not None: r['mp'] = x['mp']
    r['T'] = (r.get('t') or '').upper()

hi3 = lambda a, b: lambda v: 2 if v >= a - 1e-9 else 1 if v >= b - 1e-9 else 0
lo3 = lambda a, b: lambda v: 2 if v <= a + 1e-9 else 1 if v <= b + 1e-9 else 0
cnt3 = lambda a: lambda v: 2 if v <= 0 else 1 if v <= a else 0
RKI = [
 ('MPQA score', lambda r: r.get('mp'), hi3(90, 70), None),
 ('HH coverage', lambda r: r['cov'], hi3(.95, .90), None),
 ('Same-day missed coverage', lambda r: None if r['rm'] == 0 else r.get('sd'), hi3(.40, .30), lambda r: r['rm'] == 0),
 ('Still missed vs target', lambda r: (r['sm'] / r['tg']) if r['tg'] and r.get('sm') is not None else None, lo3(.0075, .015), None),
 ('Still missed vs recorded', lambda r: None if r['rm'] == 0 else (r['sm'] / r['rm'] if r['rm'] and r.get('sm') is not None else None), lo3(.05, .10), lambda r: r['rm'] == 0),
 ('Still refusals', lambda r: r.get('stref'), cnt3(5), None),
 ('ICM on recall', lambda r: r.get('rc'), hi3(.90, .85), None),
 ('NTs', lambda r: r.get('nt'), cnt3(5), None),
 ('TVBMCs', lambda r: r.get('tv'), cnt3(3), None),
 ('MMP in target', lambda r: mm[r['r']].get(r['k']), lo3(.05, .10), None),
 ('Still left over', lambda r: r.get('lo'), cnt3(10), None),
 ('LQAS result', lambda r: r.get('lq'), lambda v: 2 if v == 'Pass' else 1 if v == 'Intermediate' else 0, None),
]
def risk(r):
    ach = n = 0
    for nme, g, p, z in RKI:
        if z and z(r): ach += 2; n += 1; continue
        v = g(r)
        if v is None or (isinstance(v, float) and math.isnan(v)): continue
        ach += p(v); n += 1
    pct = ach / (2 * n) if n else None
    return None if pct is None else ('Low' if pct >= .8 else 'Medium' if pct >= .6 else 'High')

# ---- docx helpers ----
def shade(cell, hexc):
    tcPr = cell._tc.get_or_add_tcPr(); sh = OxmlElement('w:shd'); sh.set(qn('w:val'), 'clear'); sh.set(qn('w:color'), 'auto'); sh.set(qn('w:fill'), hexc); tcPr.append(sh)
def setcell(c, txt, bold=False, size=8.5, color=None, align=None):
    c.text = ''; p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0); p.paragraph_format.space_before = Pt(0)
    r = p.add_run(str(txt)); r.font.size = Pt(size); r.bold = bold
    if color: r.font.color.rgb = color
    if align == 'r': p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    if align == 'c': p.alignment = WD_ALIGN_PARAGRAPH.CENTER
def table(doc, head, rows, widths=None, size=8.5, num_from=1, hl=None):
    t = doc.add_table(rows=1, cols=len(head)); t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = widths is None
    for j, h in enumerate(head):
        setcell(t.rows[0].cells[j], h, True, size, RGBColor(255, 255, 255), 'c' if j >= num_from else None); shade(t.rows[0].cells[j], PUR)
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        last = hl and ri == len(rows) - 1
        for j, v in enumerate(row):
            setcell(cells[j], v, bool(last), size, None, 'r' if j >= num_from else None)
            if last: shade(cells[j], 'E8EAF6')
            elif ri % 2: shade(cells[j], 'F2F2F6')
    if widths:
        for row in t.rows:
            for j, w in enumerate(widths): row.cells[j].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t
def H(doc, txt, lvl=1):
    h = doc.add_heading(txt, lvl)
    for r in h.runs: r.font.color.rgb = TEAL if lvl == 1 else MIDC; r.font.name = 'Calibri'
    return h
def P(doc, txt, bold=False, italic=False, size=10, color=None, after=4):
    p = doc.add_paragraph(); r = p.add_run(txt); r.bold = bold; r.italic = italic; r.font.size = Pt(size)
    if color: r.font.color.rgb = color
    p.paragraph_format.space_after = Pt(after); return p
def B(doc, txt, size=10):
    p = doc.add_paragraph(style='List Bullet'); r = p.add_run(txt); r.font.size = Pt(size); p.paragraph_format.space_after = Pt(1); return p
def fig(doc, path, w=15.5):
    doc.add_picture(path, width=Cm(w)); doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

# ---- map / chart helpers ----
def ucmap(area, valf, bands, title, path, labels=False):
    g = mb.geo(); fig_, ax = plt.subplots(figsize=(6.4, 6.0 if area != 'ALL' else 6.4))
    cen, xs, ys = mb.draw(ax, area)
    rows = {(r['d'], nm(r['u'])): r for r in UC if r['r'] == CUR}
    for di, teh, name, rings in g['uc']:
        dn = mb.D5[di]
        if area != 'ALL' and dn != area: continue
        r = rows.get((dn, nm(name))); col = '#C9CFCE'
        if r is not None:
            v = valf(r)
            if v is not None:
                for lim, c, _l in bands:
                    if lim is None or v <= lim: col = c; break
        for ring in rings:
            ax.add_patch(Polygon([(x * mb.K, y) for x, y in ring], closed=True, fc=col, ec='#4B5B58', lw=0.5, zorder=2))
    if labels and area != 'ALL': mb.label_uc(ax, None, area, 6.5)
    if xs: ax.set_xlim(min(xs) - .02, max(xs) + .02); ax.set_ylim(min(ys) - .02, max(ys) + .02)
    ax.set_aspect('equal'); ax.axis('off'); ax.set_title(title, fontsize=10.5, color='#2B2D6E', weight='bold')
    handles = [Patch(fc=c, ec='#4B5B58', label=l) for l, c in [(b[2], b[1]) for b in bands]] + [Patch(fc='#C9CFCE', ec='#4B5B58', label='No data')]
    ax.legend(handles=handles, loc='lower left', fontsize=7.5, frameon=True)
    fig_.savefig(path, dpi=130, bbox_inches='tight'); plt.close(fig_)
def barchart(labels, vals, thr, title, path, fmt='{:.1f}%', ylab='%'):
    fig_, ax = plt.subplots(figsize=(7, 3.0)); cols = ['#1E8449' if (v is not None and v >= thr) else '#C0392B' for v in vals]
    ax.bar(labels, [v or 0 for v in vals], color=cols)
    ax.axhline(thr, color='#5F6B7A', ls='--', lw=1); ax.text(len(labels) - .5, thr, f' benchmark {thr:g}', color='#5F6B7A', fontsize=7.5, va='bottom', ha='right')
    for k, v in enumerate(vals):
        if v is not None: ax.text(k, v, fmt.format(v), ha='center', va='bottom', fontsize=7.5)
    ax.set_title(title, fontsize=10, color='#2B2D6E', weight='bold'); ax.tick_params(labelsize=8); ax.set_ylabel(ylab, fontsize=8)
    ax.set_ylim(0, max([v or 0 for v in vals] + [thr]) * 1.15)
    for sp in ('top', 'right'): ax.spines[sp].set_visible(False)
    plt.xticks(rotation=20 if len(labels) > 5 else 0, ha='right' if len(labels) > 5 else 'center')
    fig_.savefig(path, dpi=130, bbox_inches='tight'); plt.close(fig_)

# ---- build ----
def build(area):
    dists = DIST if area == 'ALL' else [area]
    aname = 'Kohat Division' if area == 'ALL' else 'District ' + T(area)
    fname = ('Kohat Division' if area == 'ALL' else T(area)) + '-Final-Report-' + CUR + '.docx'
    sel = lambda rows, key='d': [r for r in rows if r[key] in dists]
    uc = sel([r for r in UC if r['r'] == CUR])
    ucs = {r['k']: r for r in uc}
    units = dists if area == 'ALL' else sorted({r['T'] for r in uc})
    ukey = (lambda r: r['d']) if area == 'ALL' else (lambda r: r['T'])
    uname = lambda u: T(u)
    tg, cv, rm, cm, sm, sdc = (S(uc, k) for k in ('tg', 'cv', 'rm', 'cm', 'sm', 'sdc'))
    cov = dv(cv, tg); sdp = dv(sdc, rm)
    icm = sel([x for x in D['icm'] if x['r'] == CUR])
    seen, vac, ts, fm = S(icm, 'seen'), S(icm, 'vac'), S(icm, 'ts'), S(icm, 'fm')
    recall = dv(vac, seen); fmr = dv(fm, ts); nt = S(icm, 'nt'); tv = S(icm, 'tv')
    icms = {}  # per unit
    for u in units: icms[u] = [x for x in icm if (x['d'] if area == 'ALL' else (x['t'] or '').upper()) == u]
    ia = sel([x for x in D['icai'] if x['r'] == CUR]); it = sel([x for x in D['icti'] if x['r'] == CUR])
    icma = sel([x for x in D['icma'] if x['r'] == CUR])
    n_miss = sum(len(x['miss']) for x in icma); n_bad = S(icma, 'bad')
    aic_mon = len(ia); team_mon = len(it)
    mtr = collections.defaultdict(lambda: [0, 0])
    for x in sel([x for x in D['mt'] if x['r'] == CUR]):
        mtr[(x['s'], x['i'])][0] += x['n']; mtr[(x['s'], x['i'])][1] += x['m']
    below95 = [r for r in uc if r['cov'] is not None and r['cov'] < .95]
    rc90 = [r for r in uc if r.get('rc') is not None and r['rc'] < .90]
    lowsd = [r for r in uc if r['rm'] and r.get('sd') is not None and r['sd'] < .40]
    rk = {r['k']: risk(r) for r in uc}; rkc = collections.Counter(v for v in rk.values() if v)
    # readiness
    rdy = sel([x for x in D['rdy'] if x['r'] == CUR]); RIND = [("dpec", "DPEC held in time", "Coordination"), ("dc", "DC attended", "Coordination"), ("dho", "DHO attended", "Coordination"), ("must", "Must members attended", "Coordination"), ("ucmo", "UCMO present", "UC level"), ("ucsec", "UC secretary present", "UC level"), ("aic", "AICs trained", "Preparedness"), ("team", "Teams trained", "Preparedness"), ("fv", "Micro plan field validated by UC staff", "Preparedness"), ("adult", "Team members all above 18 years", "Team composition"), ("local", "Teams with local members", "Team composition"), ("govt", "Teams with a government accountable member", "Team composition"), ("female", "Teams with female members", "Team composition")]
    BM = {'govt': 80, 'female': 80, 'local': 80}
    rd = []
    for k, l, g in RIND:
        j = D['rdyk'].index(k); v = [x['v'][j] for x in rdy if x['v'][j] is not None]
        rd.append((g, l, BM.get(k, 100), sum(v) / len(v) if v else None))
    rd_bad = [x for x in rd if x[3] is not None and x[3] < x[2] - 1e-9]
    mpq = sel([x for x in D['mpq'] if x['r'] == CUR]); sc = [x['mp'] for x in mpq if x.get('mp') is not None]
    prof = sel([x for x in D['prof'] if x['r'] == CUR])
    # trend
    trend = []
    for rnd in ORDER:
        u2 = sel([r for r in UC if r['r'] == rnd]); i2 = sel([x for x in D['icm'] if x['r'] == rnd])
        if not u2 or not S(u2, 'tg'): continue
        trend.append((rnd, dv(S(u2, 'cv'), S(u2, 'tg')), S(u2, 'sm'), dv(S(i2, 'vac'), S(i2, 'seen')), dv(S(i2, 'fm'), S(i2, 'ts'))))
    afp = sel([x for x in D['afp'] if x['r'] == CUR]); afpd = [sum((x['a'][j] or 0) for x in afp) for j in range(6)]

    doc = Document()
    sec = doc.sections[0]; sec.left_margin = sec.right_margin = Cm(1.9); sec.top_margin = Cm(1.8); sec.bottom_margin = Cm(1.6)
    st = doc.styles['Normal']; st.font.name = 'Calibri'; st.font.size = Pt(10)
    fp = sec.footer.paragraphs[0]; fp.text = f'{aname} · Final Campaign Report · {CUR} · Kohat Division SIA Dashboard'; fp.runs[0].font.size = Pt(8); fp.runs[0].font.color.rgb = GREY
    P(doc, 'GOVERNMENT OF KHYBER PAKHTUNKHWA · POLIO ERADICATION PROGRAMME', True, size=9, color=GREY, after=10)
    t = doc.add_paragraph(); r = t.add_run(f'{aname} · {SHORT}'); r.bold = True; r.font.size = Pt(24); r.font.color.rgb = TEAL
    P(doc, 'Final Campaign Report · pre-campaign, intra-campaign and post-campaign activities', True, size=14, color=MIDC, after=2)
    P(doc, 'Prepared from the Kohat Division SIA Dashboard on 17 December 2026. Campaign days: 12–14 December 2026 (Days 1–3) and 15 December (catch-up day). Post-campaign LQAS and market survey results were not yet available at the time of writing.', italic=True, size=9, color=GREY, after=8)

    H(doc, '1. Executive summary')
    kp = doc.add_table(rows=2, cols=5); kp.style = 'Table Grid'; kp.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, (v, l) in enumerate([(f0(tg), 'Target'), (f0(cv), 'Children covered'), (pc(cov), 'Coverage %'), (pc(recall), 'ICM recall %'), (pc(sdp, 0), 'Same-day missed coverage %')]):
        col = [PUR, MID, '1E8449' if cov and cov >= .95 else 'E67E22', '1E8449' if recall and recall >= .90 else 'E67E22', '1E8449' if sdp and sdp >= .40 else 'E67E22'][j]
        W = RGBColor(255, 255, 255); setcell(kp.rows[0].cells[j], v, True, 16, W, 'c'); setcell(kp.rows[1].cells[j], l, True, 8, W, 'c'); shade(kp.rows[0].cells[j], col); shade(kp.rows[1].cells[j], col)
    doc.add_paragraph()
    P(doc, f'In {aname}, {CUR} reached {f0(cv)} of the {f0(tg)} children targeted, a coverage of {pc(cov)} against the 95% benchmark. Coverage includes children covered during Days 1–3, the control room, catch-up and left-over coverage.')
    P(doc, f'Teams recorded {f0(rm)} missed children. Same-day missed coverage was {pc(sdp,1)} against a 40% benchmark; in all, {f0(cm)} were covered by the end of the campaign and {f0(sm)} remained missed after catch-up (final still missed).')
    P(doc, f'Intra-Campaign Monitoring (ICM) checked {f0(seen)} children and found a recall of {pc(recall)} (benchmark 90%) and a finger-mark seen rate of {pc(fmr)}. {f0(aic_mon)} AIC monitoring forms and {f0(team_mon)} team monitoring forms with at least one issue were recorded.')
    P(doc, f'{f0(afpd[0]+afpd[1]+afpd[2]+afpd[3]+afpd[4]+afpd[5])} AFP cases were reported during the campaign (Days 1–3 and catch-up).' if sum(afpd) else 'No AFP cases were reported during the campaign.')
    kf = [(cov is not None and cov >= .95, f'Coverage {pc(cov)} is {"at or above" if cov and cov>=.95 else "below"} the 95% benchmark.'),
          (sdp is not None and sdp >= .40, f'Same-day missed coverage is {pc(sdp,1)} (benchmark 40%).'),
          (recall is not None and recall >= .90, f'ICM recall is {pc(recall)} (benchmark 90%).'),
          (fmr is not None and fmr >= .90, f'Finger-mark seen is {pc(fmr)} (benchmark 90%).'),
          (nt == 0, f'{f0(nt)} children were found in houses missed by teams (NT houses).'),
          (tv == 0, f'{f0(tv)} children were found in houses the team visited but missed (Team Visited But Missed the Child: TVBMC) by the ICM monitors.'),
          (n_miss + n_bad == 0, f'Monitors identified {n_miss} missed and {n_bad} poorly covered area(s).')]
    H(doc, 'Key findings', 2)
    for ok, tx in kf: B(doc, ('✓ ' if ok else '✗ ') + tx)
    nm_ = sum(1 for k in kf if k[0])
    tk = doc.add_table(rows=1, cols=1); tk.style = 'Table Grid'; shade(tk.rows[0].cells[0], 'FDF0E1')
    tk.rows[0].cells[0].text = ''; _p = tk.rows[0].cells[0].paragraphs[0]; _r = _p.add_run(f'Leadership takeaway: {nm_} of {len(kf)} headline checks were met. ' + ('Reported reach and independent verification agree.' if recall and recall >= .9 else 'Reported reach is high, but independent monitoring shows that verified quality is not yet uniform; the gaps are specific and fixable.')); _r.bold = True; _r.font.size = Pt(10); _r.font.color.rgb = TEAL
    doc.add_paragraph()

    H(doc, '2. Campaign profile')
    rows = []
    for u in units:
        uu = [r for r in uc if ukey(r) == u]; pp = [p for p in prof if (p['d'] if area == 'ALL' else (p['t'] or '').upper()) == u]
        rows.append((uname(u), len(uu), f0(S(uu, 'tg')), f0(S(pp, 'aic')), f0(S(pp, 'mob')), f0(S(pp, 'tr')), f0(S(pp, 'fix'))))
    rows.append((aname, len(uc), f0(tg), f0(S(prof, 'aic')), f0(S(prof, 'mob')), f0(S(prof, 'tr')), f0(S(prof, 'fix'))))
    table(doc, ['District' if area == 'ALL' else 'Tehsil', 'UCs', 'Target', 'AICs', 'Mobile teams', 'Transit teams', 'Fixed teams'], rows, hl=True)

    H(doc, '3. Pre-campaign activities')
    H(doc, '3.1 Readiness (NEAP)', 2)
    P(doc, f'Of {len(rd)} readiness indicators reviewed, {len(rd)-len(rd_bad)} met their benchmark and {len(rd_bad)} did not.')
    if rd_bad:
        P(doc, 'Indicators below benchmark:', True)
        for g, l, b, v in sorted(rd_bad, key=lambda x: x[3]): B(doc, f'{l}: {v:.1f}% against a benchmark of {b}%.')
    table(doc, ['Group', 'Indicator', 'Benchmark', aname], [(g, l, f'{b}%', '–' if v is None else f'{v:.1f}%') for g, l, b, v in rd], num_from=2, size=8)
    H(doc, '3.2 Micro-plan quality assessment (MPQA)', 2)
    if sc:
        P(doc, f'{len(sc)} UCs were assessed. The average MPQA score was {sum(sc)/len(sc):.1f}; {sum(1 for v in sc if v>=90)} UCs scored 90 or more, {sum(1 for v in sc if 70<=v<90)} scored 70 to 89 and {sum(1 for v in sc if v<70)} scored below 70 (benchmark: 90).')
        iss = collections.Counter()
        for x in mpq:
            for j, v in enumerate(x.get('s') or []):
                if v is not None and v < 70: iss[j] += 1
        if iss:
            P(doc, 'Main issues (UCs scoring below 70% on the item):', True)
            for j, c in iss.most_common(6): B(doc, f"{D['mpqi'][j]['l']}: {c} UC(s).")
        rows = []
        for u in units:
            v = [x['mp'] for x in mpq if x.get('mp') is not None and (x['d'] if area == 'ALL' else (x['t'] or '').upper()) == u]
            rows.append((uname(u), len(v), '–' if not v else f'{sum(v)/len(v):.1f}', sum(1 for a in v if a < 90)))
        table(doc, ['District' if area == 'ALL' else 'Tehsil', 'UCs assessed', 'Average score', 'UCs below 90'], rows)
    else: P(doc, 'No MPQA assessments were recorded for this area in this campaign.')
    H(doc, '3.3 Training of teams', 2)
    tt = [x for x in D['tt'] if x['r'] == CUR and x['src'] == 'raw' and x['D'] in dists]
    if tt:
        rows = []
        for u in units:
            q = [x for x in tt if (x['D'] if area == 'ALL' else (x['T'] or '').upper()) == u]
            if q: rows.append((uname(u), S(q, 's'), S(q, 'uc'), S(q, 'exp'), S(q, 'pa'), pc(dv(S(q, 'pa'), S(q, 'exp')), 0), S(q, 'fe')))
        rows.append((aname, S(tt, 's'), S(tt, 'uc'), S(tt, 'exp'), S(tt, 'pa'), pc(dv(S(tt, 'pa'), S(tt, 'exp')), 0), S(tt, 'fe')))
        table(doc, ['District' if area == 'ALL' else 'Tehsil', 'Sessions', 'UCs', 'Expected', 'Present', 'Attendance', 'Female'], rows, hl=True)
    else: P(doc, 'No team training sessions were monitored.')

    H(doc, '4. Intra-campaign activities')
    H(doc, '4.1 Coverage', 2)
    rows = []; cv_l = []; cv_v = []
    for u in units:
        uu = [r for r in uc if ukey(r) == u]; c = dv(S(uu, 'cv'), S(uu, 'tg'))
        rows.append((uname(u), len(uu), f0(S(uu, 'tg')), f0(S(uu, 'cv')), pc(c), sum(1 for r in uu if r['cov'] is not None and r['cov'] < .95)))
        cv_l.append(uname(u)); cv_v.append(None if c is None else 100 * c)
    rows.append((aname, len(uc), f0(tg), f0(cv), pc(cov), len(below95)))
    table(doc, ['District' if area == 'ALL' else 'Tehsil', 'UCs', 'Target', 'Covered', 'Coverage %', 'UCs below 95%'], rows, hl=True)
    p1 = f'{OUT}/c_{area}_cov.png'; barchart(cv_l, cv_v, 95, 'Coverage % against the 95% benchmark', p1); fig(doc, p1, 14)
    if below95: P(doc, 'UCs below 95%: ' + ', '.join(f"{T(r['u'])} ({pc(r['cov'])})" for r in sorted(below95, key=lambda r: r['cov'])) + '.')
    else: P(doc, 'All UCs reached the 95% coverage benchmark.')
    bands = [(.90 - 1e-9, '#D9644F', 'Below 90%'), (.95 - 1e-9, '#D4A84B', '90 to 94.9%'), (None, '#4DA27B', '95% or more')]
    p2 = f'{OUT}/m_{area}_cov.png'; ucmap(area, lambda r: r['cov'], bands, f'UC coverage · {SHORT}', p2, labels=(area != 'ALL')); fig(doc, p2, 11)

    H(doc, '4.2 Missed children and same-day catch-up', 2)
    rn, rr, cn, cf = S(uc, 'rn'), S(uc, 'rr'), S(uc, 'cn'), S(uc, 'cf')
    P(doc, f'Teams recorded {f0(rm)} missed children ({f0(rn)} not available and {f0(rr)} refusals). {f0(sdc)} ({pc(sdp,1)}) were covered on the same day. After catch-up, {f0(sm)} remained missed, of whom {f0(S(uc,"stna"))} were not available and {f0(S(uc,"stref"))} were still refusing; {f0(S(uc,"lo"))} left-over children remained.')
    rows = []
    for u in units:
        uu = [r for r in uc if ukey(r) == u]
        rows.append((uname(u), f0(S(uu, 'rm')), f0(S(uu, 'sdc')), pc(dv(S(uu, 'sdc'), S(uu, 'rm')), 0), f0(S(uu, 'cm')), f0(S(uu, 'sm')), f0(S(uu, 'stref'))))
    rows.append((aname, f0(rm), f0(sdc), pc(sdp, 0), f0(cm), f0(sm), f0(S(uc, 'stref'))))
    table(doc, ['District' if area == 'ALL' else 'Tehsil', 'Recorded missed', 'Same-day covered', 'Same-day %', 'Covered by end', 'Still missed', 'Still refusals'], rows, hl=True)
    bands2 = [(.30 - 1e-9, '#D9644F', 'Below 30%'), (.40 - 1e-9, '#D4A84B', '30 to 39.9%'), (None, '#4DA27B', '40% or more')]
    p3 = f'{OUT}/m_{area}_sd.png'; ucmap(area, lambda r: r.get('sd') if r['rm'] else None, bands2, f'Same-day missed coverage · {SHORT}', p3, labels=(area != 'ALL')); fig(doc, p3, 11)
    if lowsd: P(doc, f'{len(lowsd)} UC(s) were below the 40% same-day benchmark: ' + ', '.join(f"{T(r['u'])} ({pc(r['sd'],0)})" for r in sorted(lowsd, key=lambda r: r['sd'])[:20]) + ('' if len(lowsd) <= 20 else ' and others') + '.')
    ref = sorted([r for r in uc if (r.get('stref') or 0) > 0], key=lambda r: -r['stref'])[:8]
    if ref: P(doc, 'UCs with the most children still refusing after catch-up: ' + ', '.join(f"{T(r['u'])} ({f0(r['stref'])})" for r in ref) + '.')

    H(doc, '4.3 Benchmark score', 2)
    b1 = cov is not None and cov >= .95; b2 = sdp is not None and sdp >= .40; v3 = dv(sm, tg); b3 = v3 is not None and v3 <= .0075; v4 = dv(sm, rm); b4 = v4 is not None and v4 <= .05
    table(doc, ['Benchmark', 'Target', aname, 'Met?'], [('Coverage', '95% or more', pc(cov), 'Yes' if b1 else 'No'), ('Same-day missed coverage', '40% or more', pc(sdp, 1), 'Yes' if b2 else 'No'), ('Still missed against target', '0.75% or less', pc(v3, 2), 'Yes' if b3 else 'No'), ('Still missed against recorded', '5% or less', pc(v4, 1), 'Yes' if b4 else 'No')], num_from=1)
    need = max(0, math.ceil(.95 * tg - cv)) if tg else 0
    P(doc, f'{sum([b1,b2,b3,b4])} of 4 benchmarks were met. ' + ('Coverage is already at or above 95%.' if need == 0 else f'{f0(need)} more children needed to reach 95% coverage.'))

    H(doc, '4.4 Intra-Campaign Monitoring (ICM)', 2)
    rows = []; rl = []; rv = []
    for u in units:
        q = icms[u]; r_ = dv(S(q, 'vac'), S(q, 'seen'))
        rows.append((uname(u), f0(S(q, 'seen')), pc(r_), pc(dv(S(q, 'fm'), S(q, 'ts'))), f0(S(q, 'nt')), f0(S(q, 'tv'))))
        rl.append(uname(u)); rv.append(None if r_ is None else 100 * r_)
    rows.append((aname, f0(seen), pc(recall), pc(fmr), f0(nt), f0(tv)))
    table(doc, ['District' if area == 'ALL' else 'Tehsil', 'Children seen', 'ICM recall %', 'Finger-mark seen %', 'NTs', 'TVBMCs'], rows, hl=True)
    P(doc, 'NTs: children in houses the team did not visit. TVBMCs: Team Visited But Missed the Child.', italic=True, size=8.5, color=GREY)
    p4 = f'{OUT}/c_{area}_icm.png'; barchart(rl, rv, 90, 'ICM recall % against the 90% benchmark', p4); fig(doc, p4, 14)
    bands3 = [(.85 - 1e-9, '#D9644F', 'Below 85%'), (.90 - 1e-9, '#D4A84B', '85 to 89.9%'), (None, '#4DA27B', '90% or more')]
    p5 = f'{OUT}/m_{area}_icm.png'; ucmap(area, lambda r: r.get('rc'), bands3, f'ICM recall · {SHORT}', p5, labels=(area != 'ALL')); fig(doc, p5, 11)
    if rc90: P(doc, f'{len(rc90)} of {len([r for r in uc if r.get("rc") is not None])} monitored UCs were below 90% recall: ' + ', '.join(f"{T(r['u'])} ({pc(r['rc'],0)})" for r in sorted(rc90, key=lambda r: r['rc'])[:25]) + ('' if len(rc90) <= 25 else ' and others') + '.')
    ntu = sorted([r for r in uc if (r.get('nt') or 0) > 0], key=lambda r: -r['nt']); tvu = sorted([r for r in uc if (r.get('tv') or 0) > 0], key=lambda r: -r['tv'])
    if ntu: P(doc, 'UCs with NT children: ' + ', '.join(f"{T(r['u'])} ({f0(r['nt'])})" for r in ntu[:15]) + '.')
    if tvu: P(doc, 'UCs with TVBMC children: ' + ', '.join(f"{T(r['u'])} ({f0(r['tv'])})" for r in tvu[:15]) + '.')
    P(doc, f'ICM identified {n_miss} missed and {n_bad} poorly covered area(s) (clusters) during the campaign; each should be revisited and assigned to a named supervisor.')
    aicc = sel([x for x in D['aicc'] if x['r'] == CUR])
    if aicc: P(doc, f'AIC coverage of NEAP areas: {f0(S(aicc,"g"))} of {f0(S(aicc,"n"))} NEAP areas were covered well, and {f0(S(aicc,"f"))} were reported as failed or missed.')

    H(doc, '4.5 Process monitoring', 2)
    ai = collections.Counter(j for x in ia for j in x['i']); ti = collections.Counter(j for x in it for j in x['i'])
    al, tl = D['mtl']['aic'], D['mtl']['team']
    tr_ = lambda k, s_: (mtr[(s_, k)][0] / mtr[(s_, k)][1]) if mtr[(s_, k)][1] else None
    P(doc, f'{sum(ai.values())} issues were reported in AIC monitoring and {sum(ti.values())} in team monitoring. Each issue is one AIC or team found without a required item or practice (for example no vaccine carrier, no marker or an inaccurate tally sheet).')
    rows = [(al.get(k, k), pc(tr_(k, 'aic')), ai.get(k, 0)) for k in ['carrier', 'vials', 'marker', 'cold', 'mp', 'name', 'form', 'sup', 'ipc'] if mtr[('aic', k)][1]]
    if rows: P(doc, 'AIC indicators', True); table(doc, ['Indicator', 'Achieved', 'Issues'], rows)
    rows = [(tl.get(k, k), pc(tr_(k, 'team')), ti.get(k, 0)) for k in ['female', 'adult', 'trained', 'qmark', 'sheet', 'rmiss', 'cc_carrier', 'cc_lid', 'cc_water', 'vacc', 'away', 'afp', 'marker', 'cfm', 'map'] if mtr[('team', k)][1]]
    if rows: P(doc, 'Team indicators', True); table(doc, ['Indicator', 'Achieved', 'Issues'], rows)

    H(doc, '4.6 AFP cases by campaign day', 2)
    if sum(afpd):
        table(doc, ['Day 1', 'Day 2', 'Day 3', 'Day 4+', 'Catch-up', 'After catch-up', 'Total'], [[f0(v) for v in afpd] + [f0(sum(afpd))]], num_from=0)
        byd = collections.Counter(); [byd.update({x['d']: sum(x['a'])}) for x in afp]
        if area == 'ALL': P(doc, 'By district: ' + ', '.join(f'{T(k)} {v}' for k, v in sorted(byd.items())) + '.')
        P(doc, 'All reported AFP cases should be investigated by the surveillance team and their stool collection confirmed.')
    else: P(doc, 'No AFP cases were reported.')

    H(doc, '4.7 Triangulation of results', 2)
    rows = []
    for u in units:
        uu = [r for r in uc if ukey(r) == u]; q = icms[u]
        rows.append((uname(u), pc(dv(S(uu, 'cv'), S(uu, 'tg'))), pc(dv(S(uu, 'sdc'), S(uu, 'rm')), 0), pc(dv(S(q, 'vac'), S(q, 'seen'))), pc(dv(S(q, 'fm'), S(q, 'ts')))))
    rows.append((aname, pc(cov), pc(sdp, 0), pc(recall), pc(fmr)))
    table(doc, ['District' if area == 'ALL' else 'Tehsil', 'Reported coverage', 'Same-day missed', 'ICM recall', 'Finger-mark seen'], rows, hl=True)
    gap = (cov - recall) if cov is not None and recall is not None else None
    if gap is not None: P(doc, f'Reported coverage ({pc(cov)}) is {abs(100*gap):.1f} percentage points {"above" if gap>0 else "below"} the independently verified ICM recall ({pc(recall)}). ' + ('A gap above 5 points means reported reach should be read with care.' if gap > .05 else 'Reported and verified figures are close.'))

    H(doc, '5. Post-campaign activities')
    H(doc, '5.1 Lot Quality Assurance Sampling (LQAS)', 2)
    lq = [r for r in uc if r.get('lq')]
    if lq: P(doc, f'{sum(1 for r in lq if r["lq"]=="Pass")} of {len(lq)} UCs passed LQAS.')
    else: P(doc, f'LQAS results for {SHORT} were not yet available when this report was prepared. The risk assessment below therefore excludes the LQAS indicator; this section will be updated when results arrive.')
    H(doc, '5.2 Market survey', 2)
    P(doc, f'Market survey results for {SHORT} were not yet available when this report was prepared.')

    H(doc, '6. Risk assessment')
    P(doc, 'Each UC is scored on up to 12 indicators (MPQA, coverage, same-day missed coverage, still missed, still refusals, ICM recall, NTs, TVBMCs, MMP share, left-over children and LQAS). The share of the maximum score gives the risk: Low (80% or more), Medium (60 to 79%) or High (below 60%). Indicators without data are left out.')
    table(doc, ['Risk level', 'UCs', 'Share'], [(k, rkc.get(k, 0), pc(dv(rkc.get(k, 0), sum(rkc.values())), 0)) for k in ('High', 'Medium', 'Low')], num_from=1)
    hi = [r for r in uc if rk[r['k']] == 'High']
    if hi: P(doc, 'High-risk UCs: ' + ', '.join(f"{T(r['u'])}" for r in hi) + '.', True)
    rbands = {'High': '#D9644F', 'Medium': '#D4A84B', 'Low': '#4DA27B'}
    p6 = f'{OUT}/m_{area}_risk.png'
    ucmap(area, lambda r: {'High': 0, 'Medium': 1, 'Low': 2}.get(rk.get(r['k'])), [(0, '#D9644F', 'High risk'), (1, '#D4A84B', 'Medium risk'), (2, '#4DA27B', 'Low risk')], f'UC risk assessment · {SHORT}', p6, labels=(area != 'ALL')); fig(doc, p6, 11)

    H(doc, '7. Performance snapshots')
    H(doc, '7.1 Trend across campaigns', 2)
    table(doc, ['Campaign', 'Coverage %', 'Still missed', 'ICM recall %', 'FM seen %'], [(r[0].replace(' 2026', ''), pc(r[1]), f0(r[2]), pc(r[3]), pc(r[4])) for r in trend], num_from=1)
    if len(trend) >= 2 and trend[-1][1] is not None and trend[-2][1] is not None:
        a, b = trend[-2], trend[-1]; d_ = 100 * (b[1] - a[1])
        P(doc, f'Coverage {"rose" if d_>=0 else "fell"} by {abs(d_):.1f} percentage points compared with {a[0].replace(" 2026","")} ({pc(a[1])} to {pc(b[1])}). Still-missed children moved from {f0(a[2])} to {f0(b[2])}; ICM recall moved from {pc(a[3])} to {pc(b[3])}.')
    H(doc, f'7.2 {"District" if area=="ALL" else "Tehsil"} summaries', 2)
    pri = {}
    for u in units:
        uu = [r for r in uc if ukey(r) == u]; q = icms[u]; c = dv(S(uu, 'cv'), S(uu, 'tg')); sd_ = dv(S(uu, 'sdc'), S(uu, 'rm')); rcu = dv(S(q, 'vac'), S(q, 'seen'))
        b95 = [r for r in uu if r['cov'] is not None and r['cov'] < .95]
        P(doc, uname(u), True, color=MIDC, after=1)
        B(doc, f'Coverage {pc(c)} ({"at or above" if c and c>=.95 else "below"} the 95% benchmark); {len(b95)} of {len(uu)} UCs were below 95%.')
        B(doc, f'{pc(sd_,0)} of recorded missed children were covered on the same day (benchmark 40%).')
        B(doc, f'{f0(S(uu,"sm"))} children remained missed after catch-up.')
        B(doc, f'ICM recall {pc(rcu)}, finger-mark seen {pc(dv(S(q,"fm"),S(q,"ts")))}; {f0(S(q,"nt"))} NT and {f0(S(q,"tv"))} TVBMC children.')
        gaps = [x for x, f in (('coverage', c is not None and c < .95), ('same-day missed coverage', sd_ is not None and sd_ < .40), ('verified recall', rcu is not None and rcu < .90)) if f]
        pri[u] = gaps
        P(doc, f'{uname(u)} priority: ' + ('close the gaps in ' + ', '.join(gaps) + '.' if gaps else 'sustain current performance.'), italic=True, after=6)

    H(doc, '8. Critical findings and corrective actions')
    rows = []
    for u in units:
        uu = [r for r in uc if ukey(r) == u]; q = icms[u]; c = dv(S(uu, 'cv'), S(uu, 'tg')); sd_ = dv(S(uu, 'sdc'), S(uu, 'rm')); rcu = dv(S(q, 'vac'), S(q, 'seen'))
        b95 = [r for r in uu if r['cov'] is not None and r['cov'] < .95]
        ev = f'Coverage {pc(c)} ({len(b95)} of {len(uu)} UCs below 95%); same-day {pc(sd_,0)}; {f0(S(uu,"sm"))} still missed; ICM recall {pc(rcu)}; {f0(S(q,"nt"))} NT and {f0(S(q,"tv"))} TVBMC children.'
        act = []
        if b95: act.append('Cover ' + ', '.join(T(r['u']) for r in b95[:3]) + ' first with extra teams and map-guided sweeps.')
        if rcu is not None and rcu < .90: act.append('Re-monitor and re-train teams in low-recall UCs.')
        if S(q, 'nt'): act.append('Revisit NT houses and review team micro-plans.')
        if S(q, 'tv'): act.append('Check tally and finger-marking accuracy.')
        rows.append((uname(u), ev, ' '.join(act) or 'Sustain performance and supportive supervision.'))
    table(doc, ['District' if area == 'ALL' else 'Tehsil', 'Evidence from this campaign', 'Management response'], rows, widths=[3, 7.5, 6.5], num_from=9, size=8.5)
    P(doc, 'Cross-cutting findings', True, color=MIDC, after=2)
    if rd_bad: B(doc, 'Readiness gaps: ' + '; '.join(f'{l} {v:.0f}%' for g, l, b, v in rd_bad) + '.')
    wk = sorted([(tr_(k, 'team'), tl.get(k, k)) for k in tl if mtr[('team', k)][1] and tr_(k, 'team') is not None and tr_(k, 'team') < .90 and k not in ('tvita',)])
    if wk: B(doc, 'Team indicators below 90%: ' + ', '.join(f'{l} {pc(v,0)}' for v, l in wk) + '.')
    wk = sorted([(tr_(k, 'aic'), al.get(k, k)) for k in al if mtr[('aic', k)][1] and tr_(k, 'aic') is not None and tr_(k, 'aic') < .95 and k != 'vita'])
    if wk: B(doc, 'AIC indicators below 95%: ' + ', '.join(f'{l} {pc(v,0)}' for v, l in wk) + '.')
    B(doc, f'ICM identified {n_miss} missed and {n_bad} poorly covered areas; revisit and assign each to a named supervisor.')

    H(doc, '9. Priority actions before the next round')
    acts = []
    if rd_bad: acts.append('Close the readiness gaps before the next campaign: ' + '; '.join(l for g, l, b, v in rd_bad) + '.')
    if below95: acts.append(f'Cover the {len(below95)} UC(s) below 95% first (' + ', '.join(T(r['u']) for r in sorted(below95, key=lambda r: r['cov'])[:8]) + ').')
    if ref: acts.append('Revisit houses with children still NA or refusing during catch-up in ' + ', '.join(T(r['u']) for r in ref[:6]) + '.')
    if rc90: acts.append(f'Re-train and supervise teams in the {len(rc90)} UC(s) with recall below 90% (' + ', '.join(T(r['u']) for r in sorted(rc90, key=lambda r: r['rc'])[:10]) + (' and others' if len(rc90) > 10 else '') + ').')
    if ntu: acts.append('Re-visit NT houses in ' + ', '.join(T(r['u']) for r in ntu[:8]) + ' and review team micro-plans there.')
    if tvu: acts.append('Check finger-marking and tally accuracy in TVBMC UCs (' + ', '.join(T(r['u']) for r in tvu[:8]) + ').')
    if hi: acts.append(f'Give the {len(hi)} high-risk UC(s) intensified supervision: ' + ', '.join(T(r['u']) for r in hi[:8]) + '.')
    acts.append(f'Review LQAS and market survey results for {SHORT} as soon as they are available and plan corrective vaccination in failed UCs.')
    table(doc, ['Priority', 'Action'], [(k + 1, a) for k, a in enumerate(acts)], widths=[1.8, 15.2], num_from=9)

    H(doc, '10. Closing assessment')
    P(doc, f'{SHORT} in {aname} met {nm_} of {len(kf)} headline checks. ' + ('Reach is a solid platform, but the monitoring evidence shows that verified quality has not yet been achieved uniformly.' if nm_ < len(kf) else 'Reach and verified quality agree.'))
    ql = len(kf) - nm_
    kp = doc.add_table(rows=2, cols=4); kp.style = 'Table Grid'; kp.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, (v, l) in enumerate([(pc(cov), 'Reach'), (str(ql), 'Quality gaps'), (str(len(acts)), 'Actions'), ('Verify and close' if ql else 'Sustain', 'Direction')]):
        W = RGBColor(255, 255, 255); col = [PUR, 'E67E22', MID, '1E8449'][j]; setcell(kp.rows[0].cells[j], v, True, 14, W, 'c'); setcell(kp.rows[1].cells[j], l, True, 8, W, 'c'); shade(kp.rows[0].cells[j], col); shade(kp.rows[1].cells[j], col)
    doc.add_paragraph()
    P(doc, 'Final message for leadership: converting reported reach into consistently verified, operationally sound quality is the objective for the next round.', True)
    H(doc, 'Annex: Monitoring-to-action framework', 2)
    P(doc, 'Monitoring is valuable only when a finding changes field action. Each signal should lead to a response, an owner and evidence of closure, reviewed at the next ERM.')
    table(doc, ['Monitoring signal', 'Interpretation', 'Required response'], [
        ('Team-missed child or house (NT)', 'Preventable operational miss', 'Same-day revisit; route-map and micro-plan review; training focus'),
        ('High NA or child-away', 'Timing and revisit problem', 'Timed revisit plan with supervisor verification'),
        ('Persistent refusals', 'Community acceptance problem', 'Targeted social mobilization; influencer and religious-leader engagement; documented revisits'),
        ('Low ICM recall or finger-mark seen', 'Quality or marking gap', 'Re-train teams; supervise marking; verify tally against finger marks')], num_from=9)
    doc.save(f'{OUT}/{area}_final_dec.docx')
    return fname, dict(tg=tg, cv=cv, cov=cov, sm=sm, recall=recall, sdp=sdp, n=len(uc))

if __name__ == '__main__':
    names = {}
    for a in (sys.argv[2:] or ['ALL'] + DIST):
        fn, k = build(a); names[a] = fn; print(a, fn, k)
    json.dump(names, open(f'{OUT}/names.json', 'w'))
