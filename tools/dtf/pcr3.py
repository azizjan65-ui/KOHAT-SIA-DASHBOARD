"""New / rebuilt slides for the Post Campaign Review comparison decks (used by pcr2.py):
AIC/UCMO and team training by campaign, market survey (Task Force layout), HRA declined UCs card, ICM poorly covered / missed area maps."""
import os, re, json, math
from lib import *
from pcrlib import *
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.abspath(os.path.join(HERE, '..', '..'))
D5 = ['HANGU', 'KARAK', 'KOHAT', 'KURRAM', 'ORAKZAI']
ROUNDS = ['NID Apr 2026', 'SNID May 2026', 'SNID Sep 2026', 'SNID Nov 2026', 'NID Dec 2026']
CCOL = ['9AA7A4', '13716A', 'E3A72F', '6B4FA3']

def short(c): return c.replace(' 2026', '')
def tables(sl):
    out = []
    for sh in sl.shapes:
        if sh.has_table: out.append([[c.text.replace('\n', ' ').strip() for c in r.cells] for r in sh.table.rows])
    return out
def num(s):
    try: return float(str(s).replace(',', '').replace('%', '').strip())
    except Exception: return None

# ---------------------------------------------------------------- legend / card tightening (LQAS result slide)
def tighten_legend(sl):
    shs = list(sl.shapes)
    leg = [x for x in shs if Inches(6.85) <= x.top < Inches(7.05)]
    cards = [x for x in shs if x.shape_type == 1 and not x.has_text_frame or (x.shape_type == 1 and not x.text_frame.text.strip())]
    cards = [x for x in cards if x.width > Inches(5) and x.height > Inches(1.5) and x.top > Inches(1)]
    if not leg or not cards: return
    cd = max(cards, key=lambda x: x.width * x.height)
    inner = [x for x in shs if x not in leg and x is not cd and x.top > cd.top and x.top < cd.top + cd.height and x.top < Inches(6.8)]
    if not inner: return
    bottom = max(x.top + x.height for x in inner)
    ly = bottom + Inches(0.08); dy = ly - min(x.top for x in leg)
    for x in leg: x.top = x.top + dy
    cd.height = ly + Inches(0.3) - cd.top

# ---------------------------------------------------------------- AIC / UCMO training, by campaign
def _arr(src, key):
    i = src.find('"%s":' % key) + len(key) + 3
    return json.JSONDecoder().raw_decode(src[i:])[0]
_SRC = open(os.path.join(ROOT, 'index.html')).read()
MON = [m for m in _arr(_SRC, 'mon') if m['Source'] == 'AIC/UCMO training']
AICT = _arr(_SRC, 'aict')

def build_aic(p, area, camps, tpl, log):
    where = 'Kohat Division' if area == 'ALL' else area.title()
    key = 'DIVISION' if area == 'ALL' else area.upper()
    camps = sorted(camps, key=ROUNDS.index)
    data = {c: {m['Indicator']: m for m in MON if m['Round'] == c and m['District'] == key} for c in camps}
    have = [c for c in camps if data[c]]
    title = 'AIC/UCMO training monitoring: ' + ' vs '.join(short(c) for c in camps)
    sl = new_slide(p, tpl, title)
    if not have:
        callout(sl, 0.6, 2.0, 12.1, 1.2, [[(f'No AIC/UCMO training monitoring data is available for {where} in the campaigns of this comparison.', {'size': 14})]], 'No data', 'gold'); log.append('aic: no data'); return sl
    rows = []
    for c in camps:
        r = data[c]
        if not r: rows.append([short(c), '–', '–', '–', ('Not monitored', {'color': 'watch', 'bold': True})]); continue
        s = r.get('Sessions monitored', {}).get('N'); pa = r.get('Participants', {}).get('N'); f = r.get('Female participants %', {}).get('Pct')
        rows.append([short(c), f'{s:,}' if s is not None else '–', f'{pa:,}' if pa is not None else '–', (f'{f*100:.0f}%', tone(f, .5, .3)) if f is not None else '–', 'Monitored'])
    text(sl, 0.45, 1.2, 8.3, 0.3, 'Sessions monitored by campaign', 13, True, 'teal')
    table(sl, 0.45, 1.52, 8.3, ['Campaign', 'Sessions', 'Participants', 'Female participants (benchmark 50%)', 'Status'], rows, [1.4, 1.1, 1.3, 2.6, 1.9], row_h=0.33, head_h=0.4, size=11.5, head_size=10.5, align=['l', 'c', 'c', 'c', 'c'], floor=9)
    y = 1.52 + 0.4 + 0.33 * len(rows) + 0.2
    inds = []
    for c in have:
        for k in data[c]:
            if k not in ('Sessions monitored', 'Participants', 'Female participants %') and k not in inds: inds.append(k)
    nfull = 0
    if len(inds) > 9:
        full = [k for k in inds if all((not data[c].get(k)) or data[c][k]['Pct'] is None or data[c][k]['Pct'] >= 0.9999 for c in camps)]
        nfull = len(full); inds = [k for k in inds if k not in full]
    tb = []
    for k in inds:
        row = [k]
        for c in camps:
            m = data[c].get(k)
            row.append((f"{m['Pct']*100:.0f}%", tone(m['Pct'], 0.9, 0.6)) if m and m['Pct'] is not None else '–')
        tb.append(row)
    if nfull and not tb:
        text(sl, 0.45, y, 8.3, 0.3, f'Training indicators: all {nfull} were met (100%) in every monitored session of every campaign', 13, True, 'teal')
    else:
        text(sl, 0.45, y, 8.3, 0.3, 'Training indicators: sessions meeting each requirement' + (f' ({nfull} others at 100% in every campaign not shown)' if nfull else ''), 13, True, 'teal')
        rh = min(0.34, (6.0 - (y + 0.35 + 0.4)) / max(len(tb), 1))
        table(sl, 0.45, y + 0.33, 8.3, ['Indicator'] + [short(c) for c in camps], tb, [3.6] + [4.7 / len(camps)] * len(camps), row_h=rh, head_h=0.4, size=11.5, head_size=10.5, align=['l'] + ['c'] * len(camps), first_bold=False, floor=9)
    # issues: latest campaign with data
    c = have[-1]; r = data[c]
    below = [(k, m) for k, m in r.items() if k not in ('Sessions monitored', 'Participants', 'Female participants %') and m['Pct'] is not None and m['Pct'] < 0.9999]
    iss = [[(f"{k}: {m['Pct']*100:.0f}% ({round((1 - m['Pct']) * m['N'])} of {m['N']} sessions did not have it)", {'size': 12})] for k, m in sorted(below, key=lambda z: z[1]['Pct'])] or [[('No issues were reported: every indicator was met in every monitored session.', {'size': 12})]]
    fem = r.get('Female participants %', {}).get('Pct')
    if fem is not None and fem < 0.5: iss.append([(f'Female participants were {fem*100:.0f}% of attendees (benchmark 50%).', {'size': 12})])
    callout(sl, 9.0, 1.2, 3.9, 4.75, iss, f'Issues reported, {short(c)}', 'fail' if below else 'pass', size=12)
    # duration
    parts = []
    for c in camps:
        du = [x['du'] for x in AICT if x['r'] == c and (area == 'ALL' or x['D'] == key) and x.get('du') is not None]
        if du:
            sh = sum(1 for d in du if d < 180); mid = sum(1 for d in du if 180 <= d <= 240); lg = sum(1 for d in du if d > 240)
            parts.append(f'{short(c)}: {sh} of {len(du)} sessions under 3 hours, {mid} between 3 and 4 hours, {lg} above 4 hours')
    dur = ('Duration of training. ' + '; '.join(parts) + '.') if parts else 'Duration of training was not recorded in the AIC/UCMO monitoring of these campaigns.'
    miss = [short(c) for c in camps if not data[c]]
    if parts and len(parts) < len(camps): dur += ' Not recorded for the other campaigns.'
    callout(sl, 0.45, 6.05, 12.45, 0.62, [[(dur, {'size': 11.5})]], 'Duration of training', 'gold', size=11.5)
    note = f'Source: AIC/UCMO training monitoring, {where}.' + (f' No AIC/UCMO trainings were monitored in {", ".join(miss)}.' if miss else '')
    text(sl, 0.45, 6.72, 12.4, 0.3, note, 10, False, 'muted', italic=True)
    return sl

# ---------------------------------------------------------------- team training: indicators by campaign
def build_team_cmp(p, tpl, tr_all, log):
    rows = []; camps = None
    for s in tr_all:
        for t in tables(s):
            if t and t[0][:2] == ['Group', 'Indicator']:
                camps = t[0][2:]
                for r in t[1:]: rows.append((r[0], r[1], [num(x) for x in r[2:]]))
    if not rows or not camps: return None
    sl = new_slide(p, tpl, 'Team training monitoring: indicators by campaign')
    low = [(g, i, v) for g, i, v in rows if any(x is not None and x < 90 for x in v)]
    low.sort(key=lambda z: min(x for x in z[2] if x is not None))
    n = len(rows)
    if not low:
        callout(sl, 0.6, 1.5, 12.1, 1.2, [[(f'All {n} team training indicators were at or above the 90% benchmark in every campaign.', {'size': 14})]], 'Indicators', 'pass'); return sl
    shown = low[:16]
    tb = [[g, i] + [(f'{x:.1f}%', tone(x / 100, .9, .75)) if x is not None else '–' for x in v] for g, i, v in shown]
    text(sl, 0.45, 1.2, 12.4, 0.3, f'{len(low)} of {n} indicators were below the 90% benchmark in at least one campaign (share of monitored sessions meeting the indicator)', 13, True, 'teal')
    rh = min(0.34, 4.9 / (len(tb) + 1))
    table(sl, 0.45, 1.58, 12.4, ['Group', 'Indicator'] + camps, tb, [2.8, 4.2] + [5.4 / len(camps)] * len(camps), row_h=rh, head_h=0.4, size=11.5, head_size=10.5, align=['l', 'l'] + ['c'] * len(camps), first_bold=False, floor=9)
    note = 'Green = 90% or more, yellow = 75 to 89%, red = below 75%. – = not monitored. Lowest first.' + (f' {len(low) - 16} more indicators are below 90%.' if len(low) > 16 else '')
    text(sl, 0.45, 6.75, 12.4, 0.3, note, 10, False, 'muted', italic=True)
    return sl

# ---------------------------------------------------------------- market survey (Task Force layout)
def build_ms(p, tpl, area, ms_camp, ms_teh, log):
    if not ms_camp or not ms_teh: return None
    tc = next((t for s in ms_camp for t in tables(s) if t and t[0][0].upper() == 'CAMPAIGN'), None)
    tt = next((t for s in ms_teh for t in tables(s) if t and t[0][0] in ('Tehsil', 'District')), None)
    if not tc or not tt: return None
    camps = [c for c in tt[0][1:] if c]
    k = len(camps)
    body = tt[2:]
    names = [r[0] for r in body]
    # per row: per campaign (sites, checked, marked, fm%, missed)
    def g(r, ci): return [num(x) for x in r[1 + ci * 5:6 + ci * 5]]
    two = k > 2
    hdr = ['District' if area == 'ALL' else 'Tehsil']
    for c in camps: hdr += ([f'{c}\nChecked', f'{c}\nNo mark %'] if two else [f'{c}\nChecked', f'{c}\nNo mark', f'{c}\nNo mark %'])
    def nm(v): return (v[4] / v[1]) if v[1] else None
    rows = [[BF('Working benchmark')] + [BF('')] * (len(hdr) - 1)]
    for ci in range(k): rows[0][(1 + ci * (2 if two else 3)) + (1 if two else 2)] = BF('5% or less')
    for r in body:
        cells = [r[0]]
        for ci in range(k):
            v = g(r, ci)
            f = nm(v)
            cells += [f'{v[1]:,.0f}'] + ([] if two else [f'{v[4]:,.0f}']) + [(f'{f*100:.1f}%', tone(f, .05, .1, hi=False)) if f is not None else '–']
        rows.append(cells)
    cw = 1.7; rest = (7.4 - cw) / (len(hdr) - 1)
    rh = 0.4 if len(rows) <= 6 else (0.32 if len(rows) < 9 else 0.28)
    table(sl := new_slide(p, tpl, 'Post campaign activities: market survey'), 0.45, 1.2, 7.4, hdr, rows, [cw] + [rest] * (len(hdr) - 1), row_h=rh, head_h=0.55, size=10.5, head_size=9.5, zebra=False, bold_last=True, floor=9)
    ytab = 1.2 + 0.55 + rh * len(rows)
    card(sl, 8.05, 1.2, 4.85, 3.2); card_title(sl, 8.05, 1.2, 4.85, 'Children with a finger mark', 'Marked ÷ checked')
    ser = [(c, [(1 - nm(g(r, ci))) if nm(g(r, ci)) is not None else 0 for r in body]) for ci, c in enumerate(camps)]
    bar_chart(sl, 8.1, 1.87, 4.75, 2.5, names, ser, CCOL[:k], fmt='0%', vmin=0.8, vmax=1.0, major=0.05, lsize=8.5, gap=40, overlap=-5, font=9)
    # reasons by campaign
    rs = tc[2:]   # rows per campaign
    rcols = [x for x in tc[1][6:] if x] or ['Team did not visit', 'Team missed child', 'Child away', 'Refusal', 'Other']
    byc = {r[0]: r for r in rs}
    rrow = []
    for j, nmx in enumerate(rcols):
        cell = [nmx]
        for c in camps:
            r = byc.get(c)
            if not r: cell += ['–', '–']; continue
            miss = num(r[5]) or 0; v = num(r[6 + j]) or 0
            cell += [f'{v:,.0f}', f'{v / miss * 100:.0f}%' if miss else '–']
        rrow.append(cell)
    tot = ['Total without a finger mark']
    for c in camps:
        r = byc.get(c); tot += [f'{num(r[5]):,.0f}' if r else '–', '100%' if r else '–']
    rrow.append(tot)
    rh2 = 0.34
    y2 = ytab + 0.18
    if y2 + 0.36 + rh2 * len(rrow) > 6.55: rh2 = max(0.22, (6.55 - y2 - 0.36) / len(rrow))
    rc = 2.7; rr = (7.4 - rc) / (2 * k)
    table(sl, 0.45, y2, 7.4, ['Why the child was not marked'] + sum([[f'{c} children', f'{c} share'] for c in camps], []), rrow, [rc] + [rr] * (2 * k), row_h=rh2, head_h=0.36, size=10, head_size=9, bold_last=True, floor=8.5)
    lastc = next((c for c in reversed(camps) if byc.get(c) and num(byc[c][2])), None)
    if lastc:
        r = byc[lastc];  chk = num(r[2]); miss = num(r[5]); prev = next((byc[c] for c in reversed(camps[:camps.index(lastc)]) if byc.get(c) and num(byc[c][2])), None)
        top = max(range(len(rcols)), key=lambda j: num(r[6 + j]) or 0)
        txt = f'{lastc}: {(1 - miss / chk) * 100:.1f}% of {chk:,.0f} children checked had a finger mark; {miss:,.0f} did not ({miss / chk * 100:.1f}%' + (f', against {num(prev[5]) / num(prev[2]) * 100:.1f}% in {prev[0]})' if prev else ')') + f'. The most common reason was "{rcols[top].lower()}" ({num(r[6 + top]):,.0f} children).'
        callout(sl, 8.05, 4.6, 4.85, 1.95, [[(txt, {'size': 12})]], 'Key message')
    text(sl, 0.45, 6.72, 12.4, 0.3, 'Market survey has no programme benchmark; the working benchmark used here is 5% or less of children checked without a finger mark (watch 5 to 10%, above 10% fails). Source: market survey data.', 10, False, 'muted', italic=True)
    return sl
def BF(t): return (t, {'fill': 'E4EEEC', 'bold': True})

# ---------------------------------------------------------------- HRA: declined UCs card
def declined_card(sl, h_lists, area, bottom=False):
    rows = []
    for s in h_lists:
        if not re.match(r'^UCs declined', ttl(s), re.I): continue
        for t in tables(s):
            if t and t[0][0] == 'UC' and 'Movement' in t[0]:
                mi = t[0].index('Movement'); di = t[0].index('District') if 'District' in t[0] else None
                for r in t[1:]: rows.append((r[0], r[di] if di is not None else '', r[mi]))
    groups = [('Low to Medium', 'Low to Medium'), ('Low to High', 'Low to High'), ('Medium to High', 'Medium to High')]
    chrome, content, nts = split(sl)
    right = max((inch(x.left) + inch(x.width) for x in content), default=9.0)
    x = right + 0.2
    if x > 10.0: x = 10.0
    w = 12.9 - x
    by = max((inch(x_.top) + inch(x_.height) for x_ in content), default=5.0) + 0.2
    body = []
    for lab, key in groups:
        names = [n + (f' ({d.title()})' if area == 'ALL' and d else '') for n, d, m in rows if m.lower() == key.lower()]
        if not names and bottom: continue
        body.append([(f'{lab}: {len(names)}', {'size': 12.5, 'bold': True})])
        body.append([(', '.join(names) if names else 'None', {'size': 11.5})])
    if bottom:
        for n_ in nts: n_._element.getparent().remove(n_._element)
        body = [[(r_[0][0], {**r_[0][1], 'size': 10.5 if r_[0][1].get('bold') else 10})] for r_ in body]
        callout(sl, 0.45, by - 0.1, 12.45, max(1.3, 6.85 - by + 0.1), body, 'UCs that declined', 'fail', size=10.5)
    else: callout(sl, x, 1.2, w, 5.7, body, 'UCs that declined', 'fail', size=12)
    return x

# ---------------------------------------------------------------- ICM spot maps
def _norm(s): return re.sub(r'[^a-z0-9]', '', s.lower())
_GEO = None
def geo():
    global _GEO
    if _GEO is None: _GEO = json.load(open(os.path.join(ROOT, 'surv', 'geo.json')))
    return _GEO
def icm_rows(area, rnd):
    ic = json.load(open(os.path.join(HERE, 'icm_uc.json')))
    return [x for x in ic.get(rnd, []) if area == 'ALL' or x['d'] == area]
ICOL = ['#2E86C1', '#17A589', '#D68910', '#8E44AD']
def icm_map(area, camps, kind, data):
    import matplotlib; matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from matplotlib.patches import Polygon
    from PIL import Image
    fn = os.path.join(HERE, 'maps', f"icmc_{area}_{'-'.join(c.split()[0]+c.split()[1] for c in camps)}_{kind}.jpg")
    import mapbase as mb
    fig, ax = plt.subplots(figsize=(7.2, 5.8), dpi=200)
    cen, xs, ys = mb.draw(ax, area); m = 0.03
    xl = (min(xs) - m, max(xs) + m); yl = (min(ys) - m, max(ys) + m)
    if area != 'ALL': mb.label_uc(ax, None, area, size=7.5, dy=0.011)
    key = 'pa' if kind == 'pa' else 'ma'
    def find(x):
        c = cen.get((x['d'], _norm(x['u'])))
        if c is None: c = next((v for kk, v in cen.items() if kk[0] == x['d'] and (_norm(x['u']) in kk[1] or kk[1] in _norm(x['u']))), None)
        return c
    spots = {}
    for ci, c in enumerate(camps):
        for x in data[c]:
            if x[key] <= 0: continue
            cc = find(x)
            if cc is None: continue
            spots.setdefault((x['d'], x['u']), (cc, x['u'], []))[2].append((x[key], ci))
    base = 170 if area != 'ALL' else 150
    dx = (max(xs) - min(xs)) * (0.034 if area != 'ALL' else 0.026)
    def size(v): return base * (0.8 + 0.42 * v) if v <= 5 else base * (0.8 + 0.42 * 5) * (v / 5) ** 0.9
    for (cc, u, lst) in spots.values():
        lst = sorted(lst, key=lambda t: t[1]); n = len(lst); top = max(t[0] for t in lst)
        for j, (v, ci) in enumerate(lst):
            px = cc[0] + (j - (n - 1) / 2) * dx * (1 + 0.04 * max(top - 1, 0))
            ax.scatter([px], [cc[1]], s=size(v), fc=ICOL[ci], ec='white', lw=1.2, zorder=8)
            ax.text(px, cc[1], str(v), ha='center', va='center', fontsize=(7.5 if area != 'ALL' else 5.5) + (1 if v > 4 else 0), color='white', fontweight='bold', zorder=21)
    mb.label_districts(ax, area, xl, yl, avoid=[v[0] for v in spots.values()] if area == 'ALL' else None)
    ax.set_xlim(*xl); ax.set_ylim(*yl); ax.set_aspect('equal'); ax.axis('off'); plt.subplots_adjust(0, 0, 1, 1)
    tmp = fn.replace('.jpg', '.png'); fig.savefig(tmp, facecolor='white'); plt.close(fig)
    im = Image.open(tmp).convert('RGB'); bb = Image.eval(im.convert('L'), lambda v: 255 - v).getbbox()
    im = im.crop((max(bb[0] - 8, 0), max(bb[1] - 8, 0), min(bb[2] + 8, im.size[0]), min(bb[3] + 8, im.size[1])))
    im = im.resize((1100, round(im.size[1] * 1100 / im.size[0]))); im.save(fn, 'JPEG', quality=58, optimize=True); os.remove(tmp)
    return fn, im.size[0] / im.size[1]

GFILL = {'HANGU': 'DDEFEA', 'KARAK': 'EAF1D9', 'KOHAT': 'E6E0F0', 'KURRAM': 'F6E7D0', 'ORAKZAI': 'E1E7F2'}
TFILL = ['DDEFEA', 'EAF1D9', 'E6E0F0', 'F6E7D0']
def icm_panels(sl, x0, y0, w, rows, camps, area, per_panel, npanel, rh=0.265, allrows=None, total=False):
    """rows: list of dicts {d, t, u, v:{camp: n}} already ordered in blocks. Block = district (Division) or tehsil (district); first column is the block name, then the UC."""
    k = len(camps); gl = 'District' if area == 'ALL' else 'Tehsil'
    cols = [gl, 'Union council'] + [short(c) for c in camps]
    tehs = sorted({e['t'] for e in rows})
    def cells(e):
        g = e['d'] if area == 'ALL' else e['t']; fill = GFILL[g] if area == 'ALL' else TFILL[tehs.index(e['t']) % 4]
        r = [(g.title(), {'fill': fill, 'bold': True}), (e['u'].title(), {'fill': fill})]
        for c in camps: r.append((str(e['v'][c]), {'fill': fill, 'bold': True}) if c in e['v'] else ('–', {'fill': fill}))
        return r
    parts = [rows[i * per_panel:(i + 1) * per_panel] for i in range(npanel)]
    parts = [q for q in parts if q]
    tot_row = None
    if total:
        tot_row = [('Total', {'fill': 'D9E4E1', 'bold': True}), (f'{len(allrows or rows)} UCs', {'fill': 'D9E4E1', 'bold': True})] + [(str(sum(e['v'].get(c, 0) for e in (allrows or rows))), {'fill': 'D9E4E1', 'bold': True}) for c in camps]
    gap = 0.15; w2 = (w - gap * (len(parts) - 1)) / len(parts)
    cw = [1.0, 1.5] + [0.5] * k; sc = w2 / sum(cw); cw = [v * sc for v in cw]
    fs = 9.5 if w2 > 3.6 else 9
    for j, part in enumerate(parts):
        table(sl, x0 + j * (w2 + gap), y0, w2, cols, [cells(e) for e in part] + ([tot_row] if (tot_row and j == len(parts) - 1) else []), cw, row_h=rh, head_h=0.36, size=fs, head_size=8.5, align=['l', 'l'] + ['c'] * k, first_bold=False, zebra=False, floor=8)

def icm_rows_blocked(area, camps, key):
    data = {c: [x for x in icm_rows(area, c) if x[key] > 0] for c in camps}
    ucs = {}
    for c in camps:
        for x in data[c]:
            e = ucs.setdefault((x['d'], x['u']), {'d': x['d'], 't': x['t'], 'u': x['u'], 'v': {}}); e['v'][c] = x[key]
    gk = (lambda e: D5.index(e['d'])) if area == 'ALL' else (lambda e: e['t'])
    return data, sorted(ucs.values(), key=lambda e: (gk(e), -sum(e['v'].values()), e['u']))

def build_icm(p, tpl, area, camps, kind, log):
    camps = sorted(camps, key=ROUNDS.index); key = 'pa' if kind == 'pa' else 'ma'
    lab = 'poorly covered areas' if kind == 'pa' else 'missed areas'
    data, rows = icm_rows_blocked(area, camps, key)
    title = f'ICM: UCs with {lab}, ' + ' vs '.join(short(c) for c in camps)
    sl = new_slide(p, tpl, title); out = [sl]
    if not rows:
        callout(sl, 0.6, 1.5, 12.1, 1.0, [[(f'The ICM monitors recorded no {lab} in {"Kohat Division" if area == "ALL" else area.title()} in the compared campaigns.', {'size': 14})]], 'ICM', 'pass'); return out
    fn, ratio = icm_map(area, camps, kind, data)
    mw = min(5.3, 4.85 * ratio); mh = mw / ratio
    sl.shapes.add_picture(fn, Inches(0.45), Inches(1.25), Inches(mw), Inches(mh))
    lx = 0.5; ly = 1.25 + mh + 0.1
    for ci, c in enumerate(camps):
        rect(sl, lx, ly + 0.04, 0.16, 0.16, ICOL[ci][1:], shape=MSO_SHAPE.OVAL)
        text(sl, lx + 0.22, ly - 0.01, 1.4, 0.3, short(c), 10.5, False, 'muted'); lx += 1.45
    text(sl, 0.5, ly + 0.28, mw, 0.3, 'Number in the spot = areas found; bigger spot = more areas', 10, False, 'muted', italic=True)
    x0 = 0.45 + mw + 0.3; w = 12.9 - x0
    tots = {c: sum(x[key] for x in data[c]) for c in camps}
    text(sl, x0, 1.2, w, 0.5, f'{len(rows)} UCs with {lab}: ' + ', '.join(f'{short(c)} {len(data[c])} UCs / {tots[c]} areas' for c in camps), 11, True, 'teal')
    per = 16; first = rows[:per * 2]
    icm_panels(sl, x0, 1.75, w, first, camps, area, per, 2, allrows=rows, total=len(rows) <= per * 2)
    note = 'Source: ICM data. Areas = clusters found by monitors. UCs are grouped by ' + ('district' if area == 'ALL' else 'tehsil') + ', most areas first. – = not listed in that campaign.'
    text(sl, 0.45, 6.75, 12.4, 0.3, note + (' Continued on the next slide.' if len(rows) > per * 2 else ''), 10, False, 'muted', italic=True)
    rest = rows[per * 2:]; n = 0
    while rest:
        n += 1; sl2 = new_slide(p, tpl, title + f' (continued {n})'); out.append(sl2)
        chunk = rest[:20 * 3]; rest = rest[20 * 3:]
        icm_panels(sl2, 0.45, 1.25, 12.4, chunk, camps, area, 20, 3, rh=0.235, allrows=rows, total=not rest)
        text(sl2, 0.45, 6.75, 12.4, 0.3, 'Source: ICM data. UCs grouped by ' + ('district' if area == 'ALL' else 'tehsil') + ', most areas first. – = not listed in that campaign.', 10, False, 'muted', italic=True)
    return out

# ---------------------------------------------------------------- LQAS (one compact slide, all compared campaigns)
def build_lqas(p, tpl, area, camps, log):
    lq = json.load(open(os.path.join(HERE, 'lqas_uc.json')))
    camps = sorted(camps, key=ROUNDS.index)
    rows_by = {c: [x for x in lq.get(c, []) if area == 'ALL' or x['d'] == area] for c in camps}
    if not any(rows_by.values()): return None
    key = 'd' if area == 'ALL' else 't'
    gs = sorted({x[key] for c in camps for x in rows_by[c]}, key=(lambda g: D5.index(g)) if area == 'ALL' else (lambda g: g))
    k = len(camps)
    sl = new_slide(p, tpl, 'Post campaign activities: LQAS')
    def cellp(lots):
        if not lots: return '–'
        pr = sum(1 for x in lots if x['lq'] == 'Pass') / len(lots)
        return (f'{pr*100:.0f}%', {'fill': C['pass_s'], 'color': C['pass_'], 'bold': True} if pr >= 0.9999 else ({'fill': C['watch_s'], 'color': C['watch'], 'bold': True} if pr >= 0.5 else {'fill': C['fail_s'], 'color': C['fail'], 'bold': True}))
    hdr = ['District' if area == 'ALL' else 'Tehsil']; trs = []
    for c in camps: hdr += [f'{short(c)}\nLots', f'{short(c)}\nPass %']
    for g in gs + ['__tot']:
        row = [(g.title() if g != '__tot' else ('Division' if area == 'ALL' else area.title() + ' total'), {'bold': True} if g == '__tot' else {})]
        for c in camps:
            lots = [x for x in rows_by[c] if g == '__tot' or x[key] == g]
            row += [str(len(lots)) if lots else '–', cellp(lots)]
        trs.append(row)
    text(sl, 0.45, 1.2, 7.6, 0.3, 'LQAS result: lots sampled and share that passed (benchmark: every lot passes)', 12.5, True, 'teal')
    rh = 0.3 if len(trs) <= 7 else 0.26
    table(sl, 0.45, 1.52, 7.6, hdr, trs, [1.9] + [5.7 / (2 * k)] * (2 * k), row_h=rh, head_h=0.5, size=10.5, head_size=9.5, align=['l'] + ['c'] * (2 * k), bold_last=True, floor=9)
    ytop = 1.52 + 0.5 + rh * len(trs)
    card(sl, 8.3, 1.2, 4.6, 2.75); card_title(sl, 8.3, 1.2, 4.6, 'Lots by result', 'Pass, intermediate and fail')
    sers = [(nm, [sum(1 for x in rows_by[c] if x['lq'] == nm) for c in camps]) for nm in ('Pass', 'Intermediate', 'Fail')]
    bar_chart(sl, 8.35, 1.85, 4.5, 2.05, [short(c) for c in camps], sers, [C['pass_'], C['watch'], C['fail']], stacked=True, fmt='0;;', lsize=10, gap=45, font=9.5)
    # reasons
    RS = [('Child away', 'l1'), ('Refused', 'l2'), ('Team missed child', 'l3'), ('Team did not visit', 'l4'), ('Newborn', 'l5'), ('Newly arrived or migrant', 'l6')]
    tots = {c: sum(x['lm'] for x in rows_by[c]) for c in camps}
    rr = []
    for nm, kk in RS:
        row = [nm]
        for c in camps:
            v = sum(x[kk] for x in rows_by[c]); row += [str(v) if rows_by[c] else '–', f'{v / tots[c] * 100:.0f}%' if tots[c] else '–']
        rr.append(row)
    rr.append(['Total missed children'] + sum([[str(tots[c]) if rows_by[c] else '–', '100%' if tots[c] else '–'] for c in camps], []))
    y2 = max(ytop + 0.2, 4.1)
    text(sl, 0.45, y2 - 0.02, 6.3, 0.3, 'Missed children found in the lots, by reason', 12.5, True, 'teal')
    rh2 = min(0.27, (6.6 - (y2 + 0.3) - 0.45) / len(rr))
    table(sl, 0.45, y2 + 0.3, 6.3, ['Reason'] + sum([[f'{short(c)}\nchildren', f'{short(c)}\nshare'] for c in camps], []), rr, [1.9] + [4.4 / (2 * k)] * (2 * k), row_h=rh2, head_h=0.45, size=9.5, head_size=8.5, bold_last=True, floor=8)
    # UCs that did not pass
    bad = [(c, x) for c in reversed(camps) for x in sorted(rows_by[c], key=lambda z: -z['lm']) if x['lq'] != 'Pass']
    text(sl, 6.95, y2 - 0.02, 5.95, 0.3, 'UCs that did not pass LQAS', 12.5, True, 'teal')
    if not bad:
        callout(sl, 6.95, y2 + 0.3, 5.95, 0.8, [[('Every lot sampled passed LQAS.', {'size': 12})]], 'LQAS', 'pass', size=12)
    else:
        cap = max(3, int((6.6 - (y2 + 0.3) - 0.4) / 0.27))
        trows = []
        for c, x in bad[:cap]:
            vals = [x[kk] for _, kk in RS]; mx = max(vals); main = ' / '.join(nm for (nm, _), v in zip(RS, vals) if v == mx and mx > 0) or '–'
            trows.append([short(c), x['u'].title(), (x['d'] if area == 'ALL' else x['t']).title(), (x['lq'], {'fill': C['fail_s'] if x['lq'] == 'Fail' else C['watch_s'], 'color': 'fail' if x['lq'] == 'Fail' else 'watch', 'bold': True}), str(x['lm']), (main, {'size': 8.5})])
        table(sl, 6.95, y2 + 0.3, 5.95, ['Campaign', 'UC', 'District' if area == 'ALL' else 'Tehsil', 'Result', 'Missed', 'Main reason'], trows, [0.8, 1.2, 1.0, 1.0, 0.55, 1.4], row_h=0.27, head_h=0.35, size=9.5, head_size=9, align=['l', 'l', 'l', 'c', 'c', 'l'], first_bold=False, floor=8)
        if len(bad) > cap: text(sl, 6.95, 6.62, 5.95, 0.25, f'{len(bad) - cap} more UCs did not pass in the earlier campaigns.', 9.5, False, 'muted', italic=True)
    text(sl, 0.45, 6.75, 12.4, 0.3, 'LQAS: one lot per sampled UC (pass, intermediate, fail). Benchmark: every lot passes. Reasons are the missed children found unvaccinated in the lots. – = no lots sampled.', 10, False, 'muted', italic=True)
    return sl

# ---------------------------------------------------------------- MPQA: failed UCs added to the intermediate-UC slide
def merge_mpqa(inter, fail):
    import copy as _c
    tb = next((sh for sh in inter.shapes if sh.has_table), None); tf = next((sh for sh in fail.shapes if sh.has_table), None)
    if tb is None or tf is None: return
    rows_f = list(tf.table._tbl.tr_lst)[1:]
    if not rows_f: return
    tbl = tb.table._tbl
    for tr in rows_f: tbl.append(_c.deepcopy(tr))
    n = len(tbl.tr_lst) - 1
    top = inch(tb.top); head = 0.6
    rh = min(0.55, (6.0 - top - head) / n)
    trs = list(tbl.tr_lst); trs[0].set('h', str(int(Inches(head))))
    for tr in trs[1:]: tr.set('h', str(int(Inches(rh))))
    tb.height = Inches(head + rh * n)
    if rh < 0.5:
        fs = 9 if rh >= 0.36 else 8
        for r in tb.table.rows:
            for c in r.cells:
                for pa in c.text_frame.paragraphs:
                    for ru in pa.runs: ru.font.size = Pt(fs)
    # summary text boxes below the table
    ft = [sh for sh in fail.shapes if sh.has_text_frame and sh.text_frame.text.startswith(('1 of', '2 of', '3 of', '4 of', '5 of', '6 of', '7 of', '8 of', '9 of')) and 'assessed' in sh.text_frame.text]
    it = [sh for sh in inter.shapes if sh.has_text_frame and 'assessed UCs' in sh.text_frame.text]
    if it:
        s0 = it[0]
        if ft:
            p0 = s0.text_frame.paragraphs[0]; r0 = p0.runs[0]
            np_ = _c.deepcopy(p0._p); s0.text_frame._txBody.append(np_)
            from pptx.text.text import _Paragraph
            pp = _Paragraph(np_, s0.text_frame)
            pp.runs[0].text = 'Failed: ' + ft[0].text_frame.text
            for x in pp.runs[1:]: x.text = ''
        s0.top = Inches(inch(tb.top) + head + rh * n + 0.05); s0.height = Inches(0.55)
        for sh in inter.shapes:
            if sh.has_text_frame and sh.text_frame.text.startswith('Score colours'): sh.top = Inches(6.8)
    for sh in inter.shapes:
        if sh.has_text_frame and sh.top < Inches(0.95) and sh.width > Inches(5) and 'NEEDING' in sh.text_frame.text:
            settext(sh, sh.text_frame.text.replace('UCs NEEDING IMPROVEMENT (MPQA 70–89%)', 'UCs needing improvement (70–89%) and failed (below 70%)'))
