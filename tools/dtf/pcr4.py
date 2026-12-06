"""Division-deck (ALL) pre-campaign slides built district-wise: AIC/UCMO, team training, team indicators, readiness. Plus MPQA result column / legend helpers."""
import os, re, json, copy
from lib import *
from pcrlib import *
import pcr3
from pcr3 import tables, num, short, ROUNDS, _SRC, _arr
D5 = ['HANGU', 'KARAK', 'KOHAT', 'KURRAM', 'ORAKZAI']; DN = ['Hangu', 'Karak', 'Kohat', 'Kurram', 'Orakzai']
MON = [m for m in _arr(_SRC, 'mon') if m['Source'] == 'AIC/UCMO training']
TT = _arr(_SRC, 'tt'); TTI = _arr(_SRC, 'ttind')
PINK = 'FBE9E7'
def hasdata(c): return any(m['Round'] == c and m['District'] == 'DIVISION' for m in MON)

# ------------------------------------------------------------ slide 11: AIC/UCMO training by district
def aic_d(p, tpl, camps, log):
    camps = sorted(camps, key=ROUNDS.index)
    ttl_ = 'AIC/UCMO training monitoring by district: ' + ' vs '.join(short(c) for c in camps)
    sl = new_slide(p, tpl, ttl_)
    def get(c, d, ind):
        return next((m for m in MON if m['Round'] == c and m['District'] == d and m['Indicator'] == ind), None)
    # left: sessions and female participants by district, per campaign
    hdr = ['District']; 
    for c in camps: hdr += [f'{short(c)}\nSessions', f'{short(c)}\nFemale %']
    rows = []
    for d, nm in list(zip(D5, DN)) + [('DIVISION', 'Division')]:
        r = [nm]
        for c in camps:
            s = get(c, d, 'Sessions monitored'); f = get(c, d, 'Female participants %')
            if s is None: r += ['–', '–']
            else:
                fv = f['Pct'] if f else None
                r += [str(s['N']), (f'{fv*100:.0f}%', tone(fv, .5, .4)) if fv is not None else '–']
        rows.append(r)
    nmon = [c for c in camps if hasdata(c)]
    text(sl, 0.45, 1.18, 6.3, 0.3, 'Sessions monitored and female participants (benchmark 50%)', 12.5, True, 'teal')
    k = len(camps); w = 6.3
    table(sl, 0.45, 1.52, w, hdr, rows, [1.2] + [(w - 1.2) / (2 * k)] * (2 * k), row_h=0.36, head_h=0.5, size=10.5, head_size=9, align=['l'] + ['c'] * (2 * k), bold_last=True, floor=9)
    ytab = 1.52 + 0.5 + 0.36 * 6
    miss = [short(c) for c in camps if c not in nmon]
    if miss: text(sl, 0.45, ytab + 0.08, w, 0.3, 'Not monitored: ' + ', '.join(miss) + ' (–).', 10, False, 'muted', italic=True)
    # right: indicators by district, latest campaign with data
    if nmon:
        c = max(nmon, key=ROUNDS.index)
        inds = [m['Indicator'] for m in MON if m['Round'] == c and m['District'] == 'DIVISION' and m['Indicator'] not in ('Sessions monitored', 'Participants', 'Female participants %')]
        seen = []
        for i in inds:
            if i not in seen: seen.append(i)
        tb = []
        for i in seen[:16]:
            r = [i]
            for d in D5 + ['DIVISION']:
                m = get(c, d, i); v = m['Pct'] if m else None
                r.append((f'{v*100:.0f}%', tone(v, .9, .6)) if v is not None else '–')
            tb.append(r)
        text(sl, 7.0, 1.18, 5.9, 0.3, f'Training indicators: sessions meeting each requirement, {short(c)}', 12.5, True, 'teal')
        rh = min(0.34, 4.3 / (len(tb) + 1))
        table(sl, 7.0, 1.52, 5.9, ['Indicator'] + DN + ['Division'], tb, [2.0] + [0.65] * 5 + [0.75], row_h=rh, head_h=0.42, size=10, head_size=9, align=['l'] + ['c'] * 6, first_bold=False, floor=8.5)
    # bottom: duration + issues
    aict = _arr(_SRC, 'aict')
    c0 = max(nmon, key=ROUNDS.index) if nmon else None
    du = [x['du'] for x in aict if c0 and x['r'] == c0 and x.get('du') is not None]
    if du:
        sh = sum(1 for d in du if d < 180); dur = f'Duration of training ({short(c0)}): {sh} of {len(du)} sessions ran under 3 hours.'
    else:
        dur = 'Duration of training was not recorded in the AIC/UCMO monitoring for these campaigns.'
    bel = []
    if c0:
        for d, nm in zip(D5, DN):
            low = [m['Indicator'] for m in MON if m['Round'] == c0 and m['District'] == d and m['Pct'] is not None and m['Pct'] < 0.9 and m['Indicator'] not in ('Female participants %',)]
            if low: bel.append(f"{nm}: {', '.join(low[:3])}")
    msg = dur + (' Indicators below 90%: ' + '; '.join(bel) + '.' if bel else (' Every indicator was at 90% or more in every district.' if c0 else ''))
    callout(sl, 0.45, 5.95, 12.45, 0.75, [[(msg, {'size': 11.5})]], 'Duration and issues', 'gold', size=11.5)
    text(sl, 0.45, 6.78, 12.4, 0.3, 'Source: AIC/UCMO training monitoring. Green = 90% or more, yellow = 60 to 89%, red = below 60% (female participants: 50% benchmark). – = not monitored.', 10, False, 'muted', italic=True)
    return sl

# ------------------------------------------------------------ slide 12: team training by district and campaign
def _dist_row(c, d):
    return next((x for x in TT if x['r'] == c and x['D'] == d and x['T'] is None), None)
def team_d(p, tpl, camps, key_slide, log):
    camps = sorted(camps, key=ROUNDS.index)
    have = [c for c in camps if _dist_row(c, 'DIVISION')]
    if not have: return None
    sl = new_slide(p, tpl, 'Team training monitoring by district: ' + ' vs '.join(short(c) for c in camps))
    k = len(camps)
    def cells(c, d):
        x = _dist_row(c, d)
        if not x: return ['–'] * 4
        s = x['s']; att = x['pa'] / x['exp'] if x['exp'] else None; fe = x['fe'] / x['pa'] if x['pa'] else None; u3 = x['du'][0] / s if s else None
        return [str(s), (f'{att*100:.1f}%', tone(att, .9, .8)) if att is not None else '–', (f'{fe*100:.1f}%', tone(fe, .5, .4)) if fe is not None else '–', (f'{u3*100:.0f}%', tone(u3, .05, .1, hi=False)) if u3 is not None else '–']
    groups = [('', 1)] + [(short(c), 4) for c in camps]
    hdr = ['District']; 
    for c in camps: hdr += ['Sessions', 'Attended %', 'Female %', 'Under 3 h']
    rows = [[nm] + sum([cells(c, d) for c in camps], []) for d, nm in list(zip(D5, DN)) + [('DIVISION', 'Division')]]
    text(sl, 0.45, 1.18, 12.4, 0.3, 'Team training sessions by district (attendance benchmark 90%, female share 50%, sessions under 3 hours: lower is better)', 12.5, True, 'teal')
    table(sl, 0.45, 1.55, 12.4, hdr, rows, [1.4] + [(11.0) / (4 * k)] * (4 * k), row_h=0.4, head_h=0.45, size=11, head_size=10, align=['l'] + ['c'] * (4 * k), bold_last=True, groups=groups, floor=9)
    # issues: copy bullets from the original key-findings slide
    bul = []
    if key_slide is not None:
        for sh in key_slide.shapes:
            if sh.has_text_frame and sh.text_frame.text.strip().startswith('•'):
                bul = [ln.lstrip('• ').strip() for ln in sh.text_frame.text.split('\n') if ln.strip()]
    lc = max(have, key=ROUNDS.index)
    low = []
    for d, nm in zip(D5, DN):
        x = _dist_row(lc, d)
        if not x: continue
        bad = [t for t, v in (('attendance', x['pa'] / x['exp'] if x['exp'] else 1), ) if v < .9]
        if x['fe'] / x['pa'] < .5: bad.append('female share')
        if bad: low.append(f"{nm}: {' and '.join(bad)} below benchmark")
    iss = [[(b, {'size': 11})] for b in bul[:6]] + ([[('By district, ' + short(lc) + ': ' + '; '.join(low) + '.', {'size': 11.5, 'bold': True})]] if low else [])
    callout(sl, 0.45, 5.0, 12.45, 1.72, iss or [[('No issues identified.', {'size': 12})]], f'Issues identified, {short(lc)}', 'fail', size=11.5)
    text(sl, 0.45, 6.78, 12.4, 0.3, 'Source: team training monitoring (monitors\' session records). Green = benchmark met, yellow = within 10 points, red = further below.', 10, False, 'muted', italic=True)
    return sl

# ------------------------------------------------------------ slide 13: team indicators by district
def team_ind_d(p, tpl, camps, log):
    camps = sorted(camps, key=ROUNDS.index)
    have = [c for c in camps if _dist_row(c, 'DIVISION')]
    if not have: return None
    lc = max(have, key=ROUNDS.index); prev = [c for c in camps if c != lc]
    sl = new_slide(p, tpl, 'Team training monitoring: indicators by district and campaign')
    def val(c, d, k):
        x = _dist_row(c, d); return x['i'].get(k) if x else None
    rows = []
    for t in TTI:
        k = t['k']; vs = [val(c, 'DIVISION', k) for c in camps] + [val(lc, d, k) for d in D5]
        vv = [v for v in vs if v is not None]
        if vv and min(vv) < 90: rows.append((t, vs, min(vv)))
    rows.sort(key=lambda r: r[2])
    n = len(TTI); shown = rows[:15]
    hdr = ['Group', 'Indicator'] + [f'{short(c)}\nDivision' for c in camps] + [f'{short(lc)}\n{nm}' for nm in DN]
    tb = [[t['g'].replace('Stalls established with a stall keeper', 'Stalls: established').replace('Stalls conducted as per SOPs', 'Stalls: per SOPs'), t['l']] + [(f'{v:.1f}%', tone(v / 100, .9, .75)) if v is not None else '–' for v in vs] for t, vs, m in shown]
    text(sl, 0.45, 1.18, 12.4, 0.3, f'{len(rows)} of {n} indicators were below 90% in at least one campaign or district (share of monitored sessions meeting the indicator)', 12.5, True, 'teal')
    kk = len(camps) + 5; rh = min(0.33, 4.9 / (len(tb) + 1.4))
    table(sl, 0.45, 1.55, 12.45, hdr, tb, [1.7, 2.9] + [(12.45 - 4.6) / kk] * kk, row_h=rh, head_h=0.5, size=10.5, head_size=9, align=['l', 'l'] + ['c'] * kk, first_bold=False, floor=9)
    text(sl, 0.45, 6.78, 12.4, 0.3, f'Green = 90% or more, yellow = 75 to 89%, red = below 75%. – = not monitored. Lowest first. Districts are shown for {short(lc)} (latest campaign).' + (f' {len(rows) - 15} more indicators are below 90%.' if len(rows) > 15 else ''), 10, False, 'muted', italic=True)
    return sl

# ------------------------------------------------------------ slide 14: readiness by campaign, districts for the latest
def ready_d(p, tpl, rd_camp, rd_teh, camps, log):
    if not rd_camp or not rd_teh: return None
    tc = next((t for t in tables(rd_camp[0]) if t and t[0][:2] == ['Group', 'Indicator']), None)
    td = next((t for t in tables(rd_teh[0]) if t and t[0][:2] == ['Group', 'Indicator']), None)
    if not tc or not td: return None
    cc = tc[0][3:]; lc = cc[-1]; dcols = td[0][3:]
    ttl_ = 'Readiness indicators by district and campaign'
    sl = new_slide(p, tpl, ttl_)
    byk = {r[1]: r for r in td[1:]}
    hdr = ['Group', 'Indicator', 'Bench-\\nmark'] + [f'{c}\nDivision' for c in cc[:-1]] + [f'{lc}\n{d}' for d in dcols]
    hdr = [h.replace('\\n', '\n') for h in hdr]
    tb = []
    for r in tc[1:]:
        bm = num(r[2]); row = [r[0], r[1], (r[2], {'fill': 'DCE9F7', 'bold': True})]
        for x in r[3:-1]:
            v = num(x); row.append((x, tone(v / 100, bm / 100) if v is not None else {}) if v is not None else '–')
        # latest campaign by district (match indicator text prefix)
        dr = next((q for kq, q in byk.items() if kq[:20] == r[1][:20]), None)
        for j, d in enumerate(dcols):
            x = dr[3 + j] if dr else '–'; v = num(x)
            row.append((x, tone(v / 100, bm / 100)) if v is not None else '–')
        tb.append(row)
    nc = len(cc) - 1 + len(dcols)
    text(sl, 0.45, 1.18, 12.4, 0.3, f'NEAP readiness: Division by campaign, and every district for {lc}', 12.5, True, 'teal')
    rh = min(0.33, 4.9 / (len(tb) + 1.4))
    table(sl, 0.45, 1.55, 12.45, hdr, tb, [1.5, 3.0, 0.7] + [(12.45 - 5.2) / nc] * nc, row_h=rh, head_h=0.5, size=10.5, head_size=9, align=['l', 'l', 'c'] + ['c'] * nc, first_bold=False, floor=9)
    text(sl, 0.45, 6.78, 12.4, 0.3, 'Average of UC-level readiness. Green = benchmark achieved, red = below the benchmark, blue = benchmark.', 10, False, 'muted', italic=True)
    return sl

# ------------------------------------------------------------ MPQA: result column and colour legend
def mpqa_result_col(sl):
    tb = next((sh for sh in sl.shapes if sh.has_table), None)
    if tb is None: return
    t = tb.table; tbl = t._tbl
    hdr = [c.text for c in t.rows[0].cells]
    if 'MPQA result' in hdr or 'Over-all %' not in hdr: return
    j = hdr.index('Over-all %')
    grid = tbl.tblGrid; gcs = list(grid.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}gridCol'))
    wj = int(gcs[j].get('w')); newc = copy.deepcopy(gcs[j]); newc.set('w', str(int(Inches(1.15)))); gcs[j].addnext(newc)
    last = gcs[-1]; last.set('w', str(max(int(last.get('w')) - int(Inches(1.15)), int(Inches(2.0)))))
    for ri, tr in enumerate(list(tbl.tr_lst)):
        tcs = tr.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}tc')
        nt = copy.deepcopy(tcs[j]); tcs[j].addnext(nt)
    from pptx.table import _Cell
    for ri, row in enumerate(t.rows):
        cell = row.cells[j + 1]
        if ri == 0: val, fill, col = 'MPQA result', None, None
        else:
            v = num(row.cells[j].text)
            val, fill, col = (('Failed', C['fail_s'], C['fail']) if v is not None and v < 70 else (('Intermediate', C['watch_s'], C['watch']) if v is not None and v < 90 else ('Passed', C['pass_s'], C['pass_'])))
        tf = cell.text_frame
        for pa in tf.paragraphs[1:]: pa._p.getparent().remove(pa._p)
        pa = tf.paragraphs[0]
        for ru in pa.runs[1:]: ru._r.getparent().remove(ru._r)
        ru = pa.runs[0]; ru.text = val
        if ri:
            ru.font.bold = True; ru.font.color.rgb = rgb(col); cell.fill.solid(); cell.fill.fore_color.rgb = rgb(fill)
def mpqa_legend(sl, y=6.78, x=0.45):
    # update an existing Passed / Intermediate / Failed legend, else add one
    ex = {s.text_frame.text.strip(): s for s in sl.shapes if s.has_text_frame and s.text_frame.text.strip() in ('Passed', 'Intermediate', 'Failed')}
    lab = {'Passed': 'Passed: 90% or more', 'Intermediate': 'Intermediate: 70–89%', 'Failed': 'Failed: below 70%'}
    if len(ex) == 3:
        for k, s in ex.items(): settext(s, lab[k]); s.width = Inches(2.4)
        return
    for sh in list(sl.shapes):
        if sh.has_text_frame and sh.text_frame.text.startswith('Score colours'):
            t = sh.text_frame.text; m = re.search(r'\|\s*(SBC.*)$', t)
            if m: settext(sh, m.group(1)); sh.left = Inches(7.0); sh.top = Inches(y - 0.04); sh.width = Inches(5.9)
            else: sh._element.getparent().remove(sh._element)
    cols = [('Passed: 90% or more', C['pass_']), ('Intermediate: 70–89%', C['watch']), ('Failed: below 70%', C['fail'])]
    xx = x
    for lb, cl in cols:
        rect(sl, xx, y + 0.04, 0.17, 0.17, cl); text(sl, xx + 0.25, y - 0.01, 2.0, 0.3, lb, 10.5, False, 'muted'); xx += 2.15

# ------------------------------------------------------------ HRA maps slide: re-lay out maps, chart and key points over the full slide
def fix_hra(sl):
    shs = [s for s in sl.shapes if s.top > Inches(1.05) and s.top < Inches(7.0)]
    pics = sorted([s for s in shs if s.shape_type == 13], key=lambda s: s.left)
    chart = next((s for s in shs if s.has_chart), None)
    if len(pics) < 2 or chart is None: return
    mid = pics[1].left - Inches(0.05)
    titles = sorted([s for s in shs if s.has_text_frame and s.text_frame.text.startswith('SNID') and s.top < Inches(1.4)], key=lambda s: s.left)
    legs = [s for s in shs if s.shape_type != 13 and s is not chart and Inches(4.3) < s.top < Inches(4.8) and s.width < Inches(1.5)]
    keyb = sorted([s for s in shs if s.shape_type == 1 and s.width < Inches(0.1) and s.top > Inches(4.7)], key=lambda s: s.top)
    keyt = sorted([s for s in shs if s.has_text_frame and s.width > Inches(5) and s.top > Inches(4.7)], key=lambda s: s.top)
    ratio = pics[0].width / pics[0].height; W_ = 4.7; H_ = W_ / ratio
    for k, pc in enumerate(pics):
        x = 0.45 + k * 4.85; ox = pc.left
        pc.left = Inches(x); pc.top = Inches(1.5); pc.width = Inches(W_); pc.height = Inches(H_)
        if k < len(titles):
            t = titles[k]; t.left = Inches(x); t.top = Inches(1.17); t.width = Inches(W_); t.height = Inches(0.3)
            for pa in t.text_frame.paragraphs:
                for ru in pa.runs: ru.font.size = Pt(13); ru.font.bold = True
        mine = [s for s in legs if (s.left < mid) == (k == 0)]
        l0 = min(s.left for s in mine) if mine else 0
        for s in mine:
            s.left = Inches(x) + (s.left - l0) * 1.0 if False else Inches(x + (s.left - l0) / 914400 * 1.0)
            s.top = Inches(1.5 + H_ + 0.1) if s.width < Inches(0.2) else Inches(1.5 + H_ + 0.06)
            if s.shape_type == 17:
                s.width = Inches(1.35)
                for pa in s.text_frame.paragraphs:
                    for ru in pa.runs: ru.font.size = Pt(11)
    chart.left = Inches(9.95); chart.top = Inches(1.2); chart.width = Inches(2.95); chart.height = Inches(H_ + 0.4)
    y0 = 1.5 + H_ + 0.55
    for i, (b, t) in enumerate(zip(keyb, keyt)):
        col = i % 2; row = i // 2
        x = 0.45 + col * 6.3; y = y0 + row * 0.5
        b.left = Inches(x); b.top = Inches(y); b.height = Inches(0.42)
        t.left = Inches(x + 0.15); t.top = Inches(y - 0.02); t.width = Inches(6.0); t.height = Inches(0.46)
        for pa in t.text_frame.paragraphs:
            for ru in pa.runs: ru.font.size = Pt(11)

def fit_table(sl, bottom=6.6):
    tb = max((s for s in sl.shapes if s.has_table), key=lambda s: s.width * s.height, default=None)
    if tb is None: return
    t = tb.table; n = len(t.rows); top = tb.top / 914400
    rh = (bottom - top) / n
    fs = max(9, min(14, int(rh * 72 / 2.6)))
    for r in t.rows:
        r.height = Inches(rh)
        for c in r.cells:
            c.margin_top = c.margin_bottom = Inches(0.02)
            for pa in c.text_frame.paragraphs:
                for ru in pa.runs: ru.font.size = Pt(fs)
    tb.height = Inches(rh * n)
def shrink_mpqa(sl):
    tb = next((s for s in sl.shapes if s.has_table), None)
    if tb is None: return
    n = len(tb.table.rows) - 1
    fs = 10 if n <= 5 else (9 if n <= 7 else 8)
    for ri, r in enumerate(tb.table.rows):
        for c in r.cells:
            for pa in c.text_frame.paragraphs:
                for ru in pa.runs: ru.font.size = Pt(fs if ri else fs)
