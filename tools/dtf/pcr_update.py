"""Add the NID Dec readiness section to every Post Campaign Review deck in decks/ and rename the deck.
Usage (repo root): python3 tools/dtf/pcr_update.py   (idempotent: skips decks already carrying part 6)"""
import sys, os, io, glob, base64, copy, re
sys.path.insert(0, os.path.dirname(__file__))
import ready
from pptx import Presentation
from pptx.util import Inches
ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..'))
NEW = 'Post Campaign Review and Pre-Campaign Readiness'
def sub(sh, a, b):
    n = 0
    for p in sh.text_frame.paragraphs:
        for r in p.runs:
            if a in r.text: r.text = r.text.replace(a, b); n += 1
    return n
def strip(p):
    # drop the embedded chart workbooks of the appended charts (files stay small; charts keep their cached values)
    from pptx.oxml.ns import qn
    for sl in list(p.slides)[-6:]:
        for sh in sl.shapes:
            if sh.has_chart:
                cp = sh.chart.part; ed = cp._element.find(qn('c:externalData'))
                if ed is not None:
                    rid = ed.get(qn('r:id')); cp._element.remove(ed); cp.drop_rel(rid)
def do(path):
    p = Presentation(io.BytesIO(base64.b64decode(open(path).read())))
    name = os.path.basename(path); m = re.match(r'(\w+?)_pcrc?_', name); area = m.group(1)
    if any('NID Dec 2026 pre-campaign readiness' in sh.text_frame.text for sh in p.slides[-6].shapes if sh.has_text_frame) if len(p.slides) > 8 else False: return 'skip'
    s0 = p.slides[0]
    for sh in s0.shapes:
        if sh.has_text_frame:
            if sh.text_frame.text.strip() == 'POST CAMPAIGN REVIEW': sub(sh, 'POST CAMPAIGN REVIEW', 'POST CAMPAIGN REVIEW AND PRE-CAMPAIGN READINESS')
            elif 'Profile · Pre-campaign' in sh.text_frame.text: sub(sh, 'HRA', 'HRA · NID Dec readiness')
    footer = None
    for sl in p.slides:
        for sh in sl.shapes:
            if sh.has_text_frame and 'Post Campaign Review' in sh.text_frame.text and sh.top > Inches(7): 
                sub(sh, 'Post Campaign Review', NEW)
                if footer is None: footer = sh.text_frame.text
    # contents slide
    c = p.slides[1]; shs = [sh for sh in c.shapes]
    items = shs[5:]
    if len(items) == 20:
        groups = [items[i:i + 4] for i in range(0, 20, 4)]
        newg = [copy.deepcopy(e._element) for e in groups[4]]
        for e in newg: c.shapes._spTree.append(e)
        shs = [sh for sh in c.shapes]; groups = [shs[5:][i:i + 4] for i in range(0, 24, 4)]
        for gi, g in enumerate(groups):
            for k_, e in enumerate(g):
                e.top = Inches(1.15 + gi * 0.95 + (0.52 if k_ == 3 else 0))
                if k_ < 2: e.height = Inches(0.8)
        g = groups[5]
        def st(sh, t):
            r = sh.text_frame.paragraphs[0].runs; r[0].text = t
            for x in r[1:]: x.text = ''
        st(g[1], '6'); st(g[2], 'NID Dec 2026 pre-campaign readiness'); st(g[3], 'NEAP readiness, AIC and team trainings, MPQA and its issues, before the next campaign')
    n = len(p.slides._sldIdLst)
    ready.section(p, area, footer or f'{area.title()} · {NEW}', n + 1)
    strip(p); buf = io.BytesIO(); p.save(buf); open(path, 'w').write(base64.b64encode(buf.getvalue()).decode()); return len(p.slides._sldIdLst)
if __name__ == '__main__':
    fs = sorted(glob.glob(os.path.join(ROOT, 'decks', '*_pcr*_*.pptx.txt'))) if len(sys.argv) < 2 else sys.argv[1:]
    for f in fs: print(os.path.basename(f), do(f), flush=True)
