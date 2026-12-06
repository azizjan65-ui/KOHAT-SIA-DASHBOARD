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
CODE = CODE.replace("'cases_map.jpg'", "'cases_map_s.jpg'")
# small copy of the spot map (keeps the 90 decks inside the artifact size limit)
sm = os.path.join(HERE, 'maps', 'cases_map_s.jpg')
if not os.path.exists(sm):
    im = Image.open(os.path.join(HERE, 'maps', 'cases_map.jpg')); im.resize((940, round(im.size[1] * 940 / im.size[0]))).save(sm, "JPEG", quality=45, optimize=True)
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
    settext(t[0], '1'); settext(t[1], 'Polio update and operational profile'); settext(t[2], 'Global and Pakistan update, polio cases, spot map of confirmed cases and the NID Dec operational profile')
    exec(CODE, ns)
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
        if len(tx) == 3 and tx[0].text_frame.text.strip() in list('12345') and not any(sh.top > Inches(7) and sh.has_text_frame and sh.text_frame.text.strip() for sh in s_.shapes if sh.top < Inches(7.2) and sh.height > Inches(0.2) and sh.width > Inches(5)):
            settext(tx[0], str(int(tx[0].text_frame.text.strip()) + 1))
    # contents slide: add the new first part
    c = p.slides[1]; shs = list(c.shapes); items = shs[5:]
    if len(items) == 20:
        groups = [items[i:i + 4] for i in range(0, 20, 4)]
        for e in groups[4]: c.shapes._spTree.append(copy.deepcopy(e._element))
        shs = list(c.shapes); groups = [shs[5:][i:i + 4] for i in range(0, 24, 4)]
        order = [groups[5]] + groups[:5]
        for gi, g in enumerate(order):
            for k_, e in enumerate(g):
                e.top = Inches(1.15 + gi * 0.95 + (0.52 if k_ == 3 else 0))
                if k_ < 2: e.height = Inches(0.8)
            settext(g[1], str(gi + 1))
        settext(order[0][2], 'Polio update and operational profile'); settext(order[0][3], 'Global and Pakistan update, polio cases, spot map and NID Dec operational profile')
    # page numbers
    for i, s_ in enumerate(p.slides):
        for sh in s_.shapes:
            if sh.has_text_frame and sh.top > Inches(7) and sh.left > Inches(11) and sh.text_frame.text.strip().isdigit(): settext(sh, str(i + 1))
    buf = io.BytesIO(); p.save(buf); open(path, 'w').write(base64.b64encode(buf.getvalue()).decode()); return len(p.slides._sldIdLst)
if __name__ == '__main__':
    fs = sorted(glob.glob(os.path.join(ROOT, 'decks', '*_pcr*_*.pptx.txt'))) if len(sys.argv) < 2 else sys.argv[1:]
    for f in fs: print(os.path.basename(f), do(f), flush=True)
