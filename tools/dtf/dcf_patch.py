"""Set the '# of DCF' row in the operational-profile table of every PCR deck (decks/*_pcr*_*.pptx.txt).
Values from the divisional profile (Hangu, Karak, Kohat, L&C Kurram, Upper Kurram, Orakzai, Division). Run after pcr_update.py."""
import sys, os, io, glob, base64
from pptx import Presentation
ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..'))
NEW = ['4', '6', '10', '9', '–', '8', '36']
DV = {'HANGU': '4', 'KARAK': '6', 'KOHAT': '10', 'KURRAM': '9', 'ORAKZAI': '8'}
def setc(c, t):
    ps = c.text_frame.paragraphs; rs = ps[0].runs
    if rs:
        rs[0].text = t
        for r in rs[1:]: r.text = ''
    else: ps[0].add_run().text = t
n = 0
for f in sorted(glob.glob(os.path.join(ROOT, 'decks', '*_pcr*_*.pptx.txt'))):
    p = Presentation(io.BytesIO(base64.b64decode(open(f).read()))); hit = 0; area = os.path.basename(f).split('_')[0]
    for s in p.slides:
        for sh in s.shapes:
            if sh.has_table:
                for r in sh.table.rows:
                    cs = list(r.cells)
                    if cs[0].text.strip() == '# of DCF' and len(cs) == 8:
                        for c, t in zip(cs[1:], NEW): setc(c, t)
                        hit += 1
                    elif cs[0].text.strip() == '# of DCF' and len(cs) == 3 and area == 'KURRAM':
                        setc(cs[1], '9'); setc(cs[2], '–'); hit += 1
                    elif cs[0].text.strip() == '# of DCF' and len(cs) == 2 and area in DV:
                        setc(cs[1], DV[area]); hit += 1
    if hit:
        b = io.BytesIO(); p.save(b); open(f, 'w').write(base64.b64encode(b.getvalue()).decode()); n += 1
    else: print('no DCF row', os.path.basename(f))
print('patched', n)
