"""Helpers to restructure Post Campaign Review decks with python-pptx: find slides by title, clone and scale slide content into a
new slide (merging slides), delete and reorder slides, renumber pages."""
import copy, re
from pptx.util import Inches, Emu
from pptx.oxml.ns import qn
from pptx.enum.shapes import MSO_SHAPE_TYPE as ST

R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
IN = 914400
def inch(v): return v / IN

def is_divider(sl):
    tx = [sh.text_frame.text.strip() for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
    return len(tx) >= 2 and len(sl.shapes) <= 5 and (tx[0].isdigit() or tx[0] == 'B') and all(sh.top > Inches(1.5) or not sh.has_text_frame or not sh.text_frame.text.strip() for sh in sl.shapes)

def ttl(sl):
    if is_divider(sl):
        tx = [sh.text_frame.text.strip() for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
        return '#' + ' '.join(tx[1:2])
    for sh in sl.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip() and sh.top < Inches(0.95): return sh.text_frame.text.strip().replace('\n', ' ')
    return ''

def settext(sh, s):
    r = sh.text_frame.paragraphs[0].runs; r[0].text = s
    for x in r[1:]: x.text = ''
    for para in sh.text_frame.paragraphs[1:]:
        for x in para.runs: x.text = ''

def _small(sh):
    rs = [r for pa in sh.text_frame.paragraphs for r in pa.runs if r.text.strip()]
    return bool(rs) and all((r.font.size is not None and r.font.size <= Emu(10.5 * 12700)) or r.font.italic for r in rs)

def _ital(sh):
    rs = [r for pa in sh.text_frame.paragraphs for r in pa.runs if r.text.strip()]
    return bool(rs) and all(r.font.italic for r in rs)

def split(sl):
    chrome, content, notes = [], [], []
    for sh in sl.shapes:
        t = sh.top
        if t < Inches(1.05) or t >= Inches(7.05): chrome.append(sh)
        elif sh.has_text_frame and sh.shape_type != ST.TABLE and sh.height < Inches(0.6) and (t > Inches(6.3) or (t > Inches(5.4) and _ital(sh))): notes.append(sh)
        else: content.append(sh)
    return chrome, content, notes

def bbox(shs):
    if not shs: return (0, 0, 0, 0)
    l = min(s.left for s in shs); t = min(s.top for s in shs); r = max(s.left + s.width for s in shs); b = max(s.top + s.height for s in shs)
    return inch(l), inch(t), inch(r - l), inch(b - t)

def content_size(sl):
    c, ct, n = split(sl); return bbox(ct)

def clone(dst, sh):
    el = copy.deepcopy(sh._element); src_part = sh.part
    for node in el.iter():
        for k, v in list(node.attrib.items()):
            if k.startswith('{%s}' % R_NS) and v in src_part.rels:
                rel = src_part.rels[v]
                if rel.is_external: continue
                node.set(k, dst.part.relate_to(rel.target_part, rel.reltype))
    ids = [int(x.get('id')) for x in dst._element.iter(qn('p:cNvPr')) if x.get('id', '').isdigit()]
    nid = max(ids + [1]) + 1
    for x in el.iter(qn('p:cNvPr')): x.set('id', str(nid)); nid += 1
    dst.shapes._spTree.append(el)
    return dst.shapes[-1]

def scale_fonts(el, s, floor=800):
    for tag in ('a:rPr', 'a:endParaRPr', 'a:defRPr'):
        for r in el.iter(qn(tag)):
            if r.get('sz'):
                sz = int(r.get('sz')); r.set('sz', str(max(int(round(sz * s)), min(sz, floor))))

def put(dst, sh, x, y, s, bb):
    """clone sh into dst scaled by s; bb is the (l,t) origin of the source block; (x,y) the target origin (inches)."""
    n = clone(dst, sh)
    l, t = inch(sh.left) - bb[0], inch(sh.top) - bb[1]
    w, h = inch(sh.width), inch(sh.height)
    n.left, n.top, n.width, n.height = Inches(x + l * s), Inches(y + t * s), Inches(w * s), Inches(h * s)
    if s < 0.999:
        scale_fonts(n._element, s)
        if n.shape_type == ST.TABLE or getattr(n, 'has_table', False):
            tb = n.table
            for c in tb.columns: c.width = int(c.width * s)
            for r in tb.rows: r.height = int(r.height * s)
            for tc in n._element.iter(qn('a:tcPr')):
                for a in ('marL', 'marR', 'marT', 'marB'):
                    if tc.get(a): tc.set(a, str(int(int(tc.get(a)) * max(s, 0.6))))
    return n

def place(dst, src, x, y, w, h, smax=1.0, smin=0.0, center=False, notes=True):
    """Place src content in the box (x,y,w,h) inches. Returns (bottom, scale) or None when it would need scale < smin."""
    chrome, content, nts = split(src)
    if not content: return y, 1.0
    bl, bt, bw, bh = bbox(content)
    nh = (max(inch(x.top) + inch(x.height) for x in nts) - min(inch(x.top) for x in nts) + 0.04) if (notes and nts) else 0
    s = min(w / bw, (h - nh) / bh, smax)
    if s < smin: return None
    ox = x + ((w - bw * s) / 2 if center else 0)
    for sh in content: put(dst, sh, ox, y, s, (bl, bt))
    bottom = y + bh * s
    if notes and nts:
        nt0 = min(inch(sh.top) for sh in nts)
        for sh in nts: put(dst, sh, ox, bottom + 0.04 + (inch(sh.top) - nt0) * s, s, (bl, inch(sh.top)))
        bottom += 0.04 + (max(inch(sh.top) + inch(sh.height) for sh in nts) - nt0) * s
    return bottom, s

def new_slide(p, tpl, title):
    lay = [l for l in p.slide_layouts if l.name == 'Blank'][0]
    sl = p.slides.add_slide(lay)
    chrome, _, _ = split(tpl)
    for sh in chrome: clone(sl, sh)
    for sh in sl.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip() and sh.top < Inches(0.95) and sh.width > Inches(5): settext(sh, title); break
    return sl

def stack(p, srcs, title, y0=1.2, y1=6.95, gap=0.12, smin=0.7):
    """Merge several slides vertically into one new slide. Returns the new slide or None when they do not fit."""
    sizes = [content_size(s) for s in srcs]
    notes = [(max(inch(x.top) + inch(x.height) for x in split(s)[2]) - min(inch(x.top) for x in split(s)[2]) + 0.04) if split(s)[2] else 0 for s in srcs]
    tot = sum(z[3] + n for z, n in zip(sizes, notes)) + gap * (len(srcs) - 1)
    avail = y1 - y0
    s = min(1.0, avail / tot) if tot else 1.0
    if s < smin: return None
    sl = new_slide(p, srcs[0], title); y = y0
    for src, z, n in zip(srcs, sizes, notes):
        r = place(sl, src, 0.45, y, 12.45, (z[3] + n) * s + 0.02, smax=s)
        y = r[0] + gap
    return sl

def drop(p, slides):
    lst = p.slides._sldIdLst; objs = list(p.slides)
    for sl in slides:
        i = objs.index(sl); el = list(lst)[i]
        p.part.drop_rel(el.rId); lst.remove(el); objs.pop(i)

def reorder(p, order):
    """order: slide objects in the desired order; any slide not listed is dropped."""
    lst = p.slides._sldIdLst; objs = list(p.slides); els = list(lst)
    m = {id(o): e for o, e in zip(objs, els)}
    for e in els: lst.remove(e)
    for o in order: lst.append(m[id(o)])
    for o in objs:
        if id(o) not in {id(x) for x in order}: p.part.drop_rel(m[id(o)].rId)

def renumber(p):
    for i, sl in enumerate(p.slides):
        for sh in sl.shapes:
            if sh.has_text_frame and sh.top > Inches(7) and sh.left > Inches(11) and sh.text_frame.text.strip().isdigit(): settext(sh, str(i + 1))

def divider_like(p, tpl, num, title, sub):
    from pptx.oxml.ns import qn as _qn
    lay = [l for l in p.slide_layouts if l.name == 'Blank'][0]
    sl = p.slides.add_slide(lay); cs = sl._element.cSld
    if tpl._element.cSld.find(_qn('p:bg')) is not None: cs.insert(0, copy.deepcopy(tpl._element.cSld.find(_qn('p:bg'))))
    for el in list(sl.shapes._spTree):
        if el.tag.endswith('}sp') or el.tag.endswith('}pic'): sl.shapes._spTree.remove(el)
    for el in tpl.shapes._spTree:
        if el.tag.endswith('}sp'): sl.shapes._spTree.append(copy.deepcopy(el))
    t = [sh for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
    settext(t[0], num); settext(t[1], title); settext(t[2], sub)
    return sl
