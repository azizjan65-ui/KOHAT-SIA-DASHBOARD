"""Start-of-deck polio update section for the Post Campaign Review decks (part 1): global and Pakistan polio update,
polio cases in Kohat Division, spot map of confirmed cases, operational profile (the same slides as the Task Force deck).
Usage (repo root): python3 tools/dtf/front.py decks/X_pcr_nov.pptx.txt ...   (not idempotent: start from the original decks)"""
import sys, os, io, glob, base64, copy, re, json, datetime
sys.path.insert(0, os.path.dirname(__file__))
from lib import *
import lib
from pptx import Presentation
from pptx.util import Inches
from pptx.oxml.ns import qn
from PIL import Image
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.abspath(os.path.join(HERE, '..', '..'))
SRC = open(os.path.join(HERE, 'build.py')).read()
def seg(a, b):
    i = SRC.index(a); j = SRC.index(b, i); return SRC[i:j]
CODE = seg('# ------------------------------------------------------------------ 3 global', '# ------------------------------------------------------------------ 7 most recent case: Karak') + \
       seg('# ------------------------------------------------------------------ 7 profile', '# ------------------------------------------------------------------ 9 coverage')
GLOB = seg('# ------------------------------------------------------------------ 3 global', '# ------------------------------------------------------------------ 5 cases table')
CODE = CODE.replace("'cases_map.jpg'", "'cases_map_s.jpg'")
# small copy of the spot map (keeps the 90 decks inside the artifact size limit)
sm = os.path.join(HERE, 'maps', 'cases_map_s.jpg')
if not os.path.exists(sm):
    im = Image.open(os.path.join(HERE, 'maps', 'cases_map.jpg')); im.resize((940, round(im.size[1] * 940 / im.size[0]))).save(sm, "JPEG", quality=45, optimize=True)

DCODE = r"""
import datetime as _dt, re as _re
DI = D.index(AREA); DN = AREA.title()
mon = lambda s_: _dt.datetime.strptime(s_, '%d-%m-%Y').strftime('%-d %b %Y')
dc = sorted([c for c in d['confirmed'] if c['d'] == DI], key=lambda c: _dt.datetime.strptime(c['onset'], '%d-%m-%Y'), reverse=True)
wpd = [c for c in dc if c['cls'] == 'WPV1']; cpd = [c for c in dc if c['cls'] != 'WPV1']
cm = json.load(open(os.path.join(HERE, 'maps', 'case_maps.json')))
if dc:
    sl = dk.slide(); header(dk, sl, f'Polio cases in {DN} district', f'Confirmed (WPV1) and polio-compatible cases, 2019 to 2026', None, source='Source: EOC confirmed and compatible case list. RI = routine immunization OPV doses; SIA = doses received in campaigns.')
    kpi(sl, 0.5, 1.28, 2.3, 1.15, str(len(wpd)), 'WPV1 cases', '2019 to 2026', tone='fail' if wpd else 'pass')
    kpi(sl, 2.95, 1.28, 2.3, 1.15, str(len(cpd)), 'Compatible cases', '2019 to 2026', tone='watch' if cpd else 'pass')
    kpi(sl, 5.4, 1.28, 2.3, 1.15, mon(dc[0]['onset']), 'Latest onset', f"{dc[0]['ucn'].title()} UC", tone='fail')
    rows = [[(c['cls'], {'fill': C['fail_s'] if c['cls'] == 'WPV1' else C['watch_s'], 'color': 'fail' if c['cls'] == 'WPV1' else 'watch', 'bold': True}), str(c['year']), c['teh'].title(), c['ucn'].title(), c['epid'], mon(c['onset']), f"{c['age']} m", c['sex'], str(c['ri']), str(c['sia'])] for c in dc]
    table(sl, 0.5, 2.65, 12.35, ['Class', 'Year', 'Tehsil', 'Union council', 'EPID number', 'Onset', 'Age', 'Sex', 'RI doses', 'SIA doses'], rows, [1.2, 0.8, 2.0, 2.2, 1.7, 1.45, 0.8, 0.6, 0.8, 0.8], row_h=0.36, head_h=0.4, size=12, align=['c', 'c', 'l', 'l', 'c', 'c', 'c', 'c', 'c', 'c'], first_bold=False)
sl = dk.slide(); header(dk, sl, f'Spot map: polio cases in {DN} district', 'Confirmed WPV1 (red) and polio-compatible (orange) cases; the number is the year of onset', None, source='Source: EOC case list and UC boundaries. Colours of the areas are tehsils.')
ih = 5.5; iw = min(ih * cm[AREA], 8.6); ih = iw / cm[AREA]
sl.shapes.add_picture(os.path.join(HERE, 'maps', f'case_{AREA}.jpg'), Inches(0.5), Inches(1.25), Inches(iw), Inches(ih))
cx = 0.5 + iw + 0.3; cw = W - cx - 0.48
if dc:
    text(sl, cx, 1.3, cw, 0.3, f'Cases in {DN}', 13, True, 'teal')
    for k_, c in enumerate(dc[:8]):
        y = 1.7 + k_ * 0.62; col = C['fail'] if c['cls'] == 'WPV1' else C['watch']
        rect(sl, cx, y, 0.09, 0.52, col)
        text(sl, cx + 0.2, y - 0.02, cw - 0.2, 0.28, f"{c['ucn'].title()} UC, {c['teh'].title()}", 11.5, True, 'ink')
        text(sl, cx + 0.2, y + 0.24, cw - 0.2, 0.28, f"{c['cls']} {c['year']}, onset {mon(c['onset'])}", 10.5, False, 'muted')
else:
    callout(sl, cx, 1.5, cw, 1.6, [[(f'No polio case (WPV1 or compatible) has been reported in {DN} from 2019 to 2026.', {'size': 13})]], 'Cases', 'pass', size=13)
# operational profile of the district
PDX = json.loads(_re.search(r'const PROFD=(\{.*?\});\s*window\.opXls', open(os.path.join(ROOT, 'index.html')).read(), _re.S).group(1))
pf = d['prof'][DI]; pv = d['profPrev'][DI]
sl = dk.slide(); header(dk, sl, f'Operational profile: {DN} district, {CAMP}', 'Target children, area in-charges and teams from the NEAP', None, source=f'Source: NEAP, {CAMP}; district operational profile (district polio office). Change is against {d["prevCamp"]}. Children are under 5 years.')
ks = [(nf(pf['hh']), 'Target children', 'under 5 years'), (nf(pf['n']), 'Union councils', f'{d["tehsils"][DI]} tehsils'), (nf(pf['aic']), 'Area in-charges', 'AICs'), (nf(pf['mob']), 'Mobile teams', ''), (nf(pf['fix']), 'Fixed teams', ''), (nf(pf['tr']), 'Transit teams', '')]
for i, (v, l, s_) in enumerate(ks): kpi(sl, 0.5 + (i % 3) * 1.9, 1.28 + (i // 3) * 1.2, 1.8, 1.08, v, l, s_)
def chg(a, b):
    x = a - b; return (f'{x:+,.0f}' if abs(x) >= 1 else '0', {'color': 'muted'})
rr = [('Target children', 'hh'), ('Union councils', 'n'), ('Area in-charges', 'aic'), ('Mobile teams', 'mob'), ('Fixed teams', 'fix'), ('Transit teams', 'tr')]
rows = [[l, nf(pf[k_]), nf(pv[k_]), chg(pf[k_], pv[k_])] for l, k_ in rr] + [['Children per mobile team', f"{pf['hpm']:.0f}", f"{pv['hpm']:.0f}", chg(pf['hpm'], pv['hpm'])]]
table(sl, 0.5, 3.8, 5.6, ['Indicator', CAMP, d['prevCamp'], 'Change'], rows, [2.0, 1.2, 1.4, 1.0], row_h=0.3, head_h=0.4, size=11, align=['l', 'c', 'c', 'c'], first_bold=False)
cols = PDX['cols']; ci = {0: [0], 1: [1], 2: [2], 3: [3, 4], 4: [5]}[DI]
num = lambda v: float(v.replace(',', '')) if v and v.replace(',', '').replace('.', '').isdigit() else None
rows = []; on = False
for r in PDX['rows']:
    if 'h' in r:
        on = r['h'] in ('EPI Tech and LHWs', 'SUPERVISORY & TECHNICAL STAFF')
        if on: rows.append([(r['h'].upper(), {'fill': C['mint'], 'color': 'teal', 'bold': True, 'size': 10})] + [('', {'fill': C['mint']})] * len(ci))
        continue
    if not on or r.get('div'): continue
    rows.append([(r['k'].replace('EPI Teach', 'EPI Techs').strip(), {'bold': False})] + [(r['v'][j] if r['v'][j] else '–') for j in ci])
tw = 6.55; cwid = [3.6] + [(tw - 3.6) / len(ci)] * len(ci)
table(sl, 6.3, 1.28, tw, ['Health workforce'] + [cols[j] for j in ci], rows, cwid, row_h=0.27, head_h=0.34, size=9.5, head_size=9.5, align=['l'] + ['c'] * len(ci), zebra=False, first_bold=False)
dh = pf['hh'] - pv['hh']
callout(sl, 6.3, 5.55, 6.55, 0.8, [[(f'{nf(pf["mob"])} mobile teams reach {nf(pf["hh"])} children, about {pf["hpm"]:.0f} per team. Target {dh:+,} against {d["prevCamp"].replace(" 2026","")}.', {'size': 11.5})]], 'Key message', size=11.5)
"""
HEAD = SRC[:SRC.index('dk = Deck(FOOT)')]
def build_ns(pres, footer):
    ns = {'__file__': os.path.join(HERE, 'build.py'), '__name__': 'front'}
    exec(HEAD, ns)
    lay = [l for l in pres.slide_layouts if l.name == 'Blank'][0]
    dk = Deck.__new__(Deck); dk.p = pres; dk.blank = lay; dk.footer = footer; dk.n = 2
    ns['dk'] = dk
    hd = ns['header']
    ns['header'] = lambda d, sl, title, sub=None, num=None, sec=None, source=None: hd(d, sl, title, sub, None, sec, source)
    return dk, ns
def settext(sh, s):
    r = sh.text_frame.paragraphs[0].runs; r[0].text = s
    for x in r[1:]: x.text = ''
def do(path):
    AREA = os.path.basename(path).split('_')[0]; DIST = AREA != 'ALL'
    p = Presentation(io.BytesIO(base64.b64decode(open(path).read())))
    n0 = len(p.slides._sldIdLst)
    footer = [sh.text_frame.text for sh in p.slides[1].shapes if sh.has_text_frame and sh.top > Inches(7) and '·' in sh.text_frame.text][0]
    dk, ns = build_ns(p, footer)
    # divider: copy of the first divider slide
    src = p.slides[2]; sl = dk.slide(); cs = sl._element.cSld
    if src._element.cSld.find(qn('p:bg')) is not None: cs.insert(0, copy.deepcopy(src._element.cSld.find(qn('p:bg'))))
    for el in list(sl.shapes._spTree):
        if el.tag.endswith('}sp') or el.tag.endswith('}pic'): sl.shapes._spTree.remove(el)
    for el in src.shapes._spTree:
        if el.tag.endswith('}sp'): sl.shapes._spTree.append(copy.deepcopy(el))
    t = [sh for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
    settext(t[0], '1'); settext(t[1], 'Polio update and operational profile'); settext(t[2], ('Global and Pakistan update, ' + AREA.title() + ' polio cases, spot map and NID Dec operational profile') if DIST else 'Global and Pakistan update, polio cases, spot map of confirmed cases and the NID Dec operational profile')
    if DIST:
        ns.update(AREA=AREA, ROOT=ROOT, HERE=HERE); exec(GLOB, ns); exec(DCODE, ns)
    else: exec(CODE, ns)
    # drop chart workbooks (keeps decks small; charts keep their cached values)
    for s_ in list(p.slides):
        for sh in s_.shapes:
            if sh.has_chart:
                cp = sh.chart.part; ed = cp._element.find(qn('c:externalData'))
                if ed is not None: rid = ed.get(qn('r:id')); cp._element.remove(ed); cp.drop_rel(rid)
    # move the new slides to sit after Contents
    lst = p.slides._sldIdLst; ids = list(lst); new = ids[n0:]
    for e in new: lst.remove(e)
    for k, e in enumerate(new): lst.insert(2 + k, e)
    k_new = len(new)
    # dividers: renumber 1..5 -> 2..6
    for i, s_ in enumerate(p.slides):
        if i < 2 + 1 or i < 2 + k_new: continue
        tx = [sh for sh in s_.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
        if len(tx) == 3 and tx[0].text_frame.text.strip() in list('123456789') and not any(sh.top > Inches(7) and sh.has_text_frame and sh.text_frame.text.strip() for sh in s_.shapes if sh.top < Inches(7.2) and sh.height > Inches(0.2) and sh.width > Inches(5)):
            settext(tx[0], str(int(tx[0].text_frame.text.strip()) + 1))
    # contents slide: add the new first part
    c = p.slides[1]; items = [sh for sh in c.shapes if Inches(1.2) < sh.top < Inches(7) and sh.top != Inches(7.12)]
    ng = len(items) // 4
    if ng >= 3 and len(items) % 4 == 0:
        groups = [items[i:i + 4] for i in range(0, len(items), 4)]
        newg = []
        for e in groups[0]:
            el = copy.deepcopy(e._element); c.shapes._spTree.append(el)
        allsh = list(c.shapes); newg = allsh[-4:]
        order = [newg] + groups
        for gi, g in enumerate(order):
            for k_, e in enumerate(g):
                e.top = Inches(1.15 + gi * 0.95 + (0.52 if k_ == 3 else 0))
                if k_ < 2: e.height = Inches(0.8)
            settext(g[1], str(gi + 1))
        settext(newg[2], 'Polio update and operational profile'); settext(newg[3], ('Global and Pakistan update, ' + AREA.title() + ' polio cases, spot map and NID Dec operational profile') if DIST else 'Global and Pakistan update, polio cases, spot map and NID Dec operational profile')
    for sh in p.slides[0].shapes:
        if sh.has_text_frame and sh.text_frame.text.startswith('Profile ·'):
            settext(sh, sh.text_frame.text.replace('Profile · ', 'Polio update · ', 1))
    # page numbers
    for i, s_ in enumerate(p.slides):
        for sh in s_.shapes:
            if sh.has_text_frame and sh.top > Inches(7) and sh.left > Inches(11) and sh.text_frame.text.strip().isdigit(): settext(sh, str(i + 1))
    buf = io.BytesIO(); p.save(buf); open(path, 'w').write(base64.b64encode(buf.getvalue()).decode()); return len(p.slides._sldIdLst)
if __name__ == '__main__':
    fs = sorted(glob.glob(os.path.join(ROOT, 'decks', '*_pcr*_*.pptx.txt'))) if len(sys.argv) < 2 else sys.argv[1:]
    for f in fs: print(os.path.basename(f), do(f), flush=True)
