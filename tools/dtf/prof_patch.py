"""Rebuild the operational-profile slide(s) inside the Post Campaign Review decks from the current NEAP data (dtf_data.json) and replace the old ones in place.
Usage (repo root): python3 tools/dtf/prof_patch.py [decks...]   (idempotent; run after extract.py and pcr_update.py)
Division decks: 'Operational profile: NID Dec 2026' + 'Operational profile: EPI technicians...'; district decks: 'Operational profile: <District> district...'."""
import sys, os, io, glob, base64, re
sys.path.insert(0, os.path.dirname(__file__))
import front
from front import *
from pptx.oxml.ns import qn
SRC_ = front.SRC
DIV = front.seg('# ------------------------------------------------------------------ 7 profile', '# ------------------------------------------------------------------ 9 coverage')
dc = front.DCODE; DIST_PROF = dc[dc.index('# operational profile of the district'):]
DIST_PRE = "import datetime as _dt, re as _re\nDI = D.index(AREA); DN = AREA.title()\n"
def title_of(s):
    t = [sh.text_frame.text for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.startswith('Operational profile:')]
    return t[0] if t else ''
def do(path):
    AREA = os.path.basename(path).split('_')[0]; DISTR = AREA != 'ALL'
    p = Presentation(io.BytesIO(base64.b64decode(open(path).read())))
    old = [i for i, s in enumerate(p.slides) if title_of(s)]
    if not old: return 'no profile slide'
    footer = [sh.text_frame.text for sh in p.slides[1].shapes if sh.has_text_frame and sh.top > Inches(7) and '·' in sh.text_frame.text][0]
    n0 = len(p.slides._sldIdLst)
    dk, ns = front.build_ns(p, footer)
    if DISTR: ns.update(AREA=AREA, ROOT=front.ROOT, HERE=front.HERE); exec(DIST_PRE + DIST_PROF, ns)
    else: exec(DIV, ns)
    for s_ in list(p.slides):
        for sh in s_.shapes:
            if sh.has_chart:
                cp = sh.chart.part; ed = cp._element.find(qn('c:externalData'))
                if ed is not None: rid = ed.get(qn('r:id')); cp._element.remove(ed); cp.drop_rel(rid)
    lst = p.slides._sldIdLst; ids = list(lst); new = ids[n0:]
    assert len(new) == len(old), (len(new), len(old))
    pos = old[0]
    olds = [ids[i] for i in old]
    for e in new: lst.remove(e)
    for k, e in enumerate(new): lst.insert(pos + k, e)
    for e in olds:
        rid = e.get(qn('r:id')); lst.remove(e); p.part.drop_rel(rid)
    for i, s_ in enumerate(p.slides):
        for sh in s_.shapes:
            if sh.has_text_frame and sh.top > Inches(7) and sh.left > Inches(11) and sh.text_frame.text.strip().isdigit(): front.settext(sh, str(i + 1))
    buf = io.BytesIO(); p.save(buf); open(path, 'w').write(base64.b64encode(buf.getvalue()).decode()); return f'{len(old)} slide(s) rebuilt, {len(p.slides._sldIdLst)} slides'
if __name__ == '__main__':
    fs = sorted(glob.glob(os.path.join(front.ROOT, 'decks', '*_pcr*_*.pptx.txt'))) if len(sys.argv) < 2 else sys.argv[1:]
    for f in fs: print(os.path.basename(f), do(f), flush=True)
