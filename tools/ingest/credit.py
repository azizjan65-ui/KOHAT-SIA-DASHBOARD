"""Title-slide credit stored on the slide LAYOUT (not selectable/deletable in normal editing) + '3 DAYS CUMULATIVE' heading for Day-1+2+3 decks."""
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from lxml import etree
from pptx.enum.text import PP_ALIGN
A='http://schemas.openxmlformats.org/drawingml/2006/main'
LOCKS=('noGrp','noSelect','noRot','noChangeAspect','noMove','noResize','noEditPoints','noAdjustHandles','noChangeArrowheads','noChangeShapeType','noTextEdit')
def _relabel3(prs,four=False):
    import re
    def fx(tf):
        for p in tf.paragraphs:
            for r in p.runs:
                t=r.text
                if four and re.search(r'Day-1\+2\+3\+4|DAY-1\+2\+3\+4',t):
                    t=t.replace('Day-1+2+3+4','4 Days Cumulative').replace('DAY-1+2+3+4','4 DAYS CUMULATIVE')
                if re.search(r'Day-1\+2\+3|DAY-1\+2\+3|Days 1-3',t):
                    t=t.replace('Day-1+2+3','3 Days Cumulative').replace('DAY-1+2+3','3 DAYS CUMULATIVE')
                t=re.sub(r'(3 Days Cumulative)\s*\(cumulative\)',r'\1',t); t=re.sub(r'(3 DAYS CUMULATIVE)\s*\(CUMULATIVE\)',r'\1',t)
                if t!=r.text: r.text=t
    def walk(shs):
        for sh in shs:
            if sh.shape_type==6: walk(sh.shapes)
            if sh.has_text_frame: fx(sh.text_frame)
            if getattr(sh,'has_table',False) and sh.has_table:
                for row in sh.table.rows:
                    for c in row.cells: fx(c.text_frame)
    for sl in prs.slides: walk(sl.shapes)
def _d3_msg(sl,dist=None,four=False):
    try:
        import csv
        txt=' '.join(sh.text_frame.text for sh in sl.shapes if sh.has_text_frame).upper()
        if dist: txt=('DIVISION' if dist=='ALL' else dist.upper())
        D5=('HANGU','KARAK','KOHAT','KURRAM','ORAKZAI')
        ds=[d for d in D5 if d in txt] if not any(w in txt for w in ('DIVISION','ALL DISTRICTS')) else list(D5)
        if len(ds)!=1 and not ('DIVISION' in txt or 'ALL DISTRICTS' in txt): ds=list(D5) if len([d for d in D5 if d in txt])!=1 else ds
        rows=[x for x in csv.DictReader(open('/mnt/user-data/uploads/Kohat Div Dashboard/Campaign Coverages/Export_tbl_controlroom NID Dec 2026.csv',encoding='utf-8-sig')) if x['District'] in ds]
        key=lambda x:(x['District'],x.get('UC') or x.get('UCName') or x.get('ucname') or '')
        t=len({key(x) for x in rows if x['Cday']=='1'}); r=len({key(x) for x in rows if x['Cday']=='3'})
        c4=len({key(x) for x in rows if x['Cday']=='4'}) if four else 1
        if four:
            try:
                cu={(x['District'].upper(),x['UC'].upper()) for x in csv.DictReader(open('/mnt/user-data/uploads/Kohat Div Dashboard/Campaign Coverages/Export_tbl_catchup NID Dec 2026.csv',encoding='utf-8-sig')) if x.get('District') in ds and x.get('UC')}
            except Exception: cu=set()
            cn_=len(cu)
            if cn_<t: return 'Catch-up day coverage partial: %d of %d UCs reported so far (missed children covered during catch-up included)'%(cn_,t)
        if r==0: return 'Day-3 coverage data pending: coverage figures cover Day-1+2 (ICM includes Day-3)'
        if r<t: return 'Day-3 coverage partial: %d of %d UCs reported so far (ICM includes full Day-3)'%(r,t)
        return None
    except Exception: return None
def apply(prs, three=False, pending=False, dist=None, four=False):
    sl=prs.slides[0]
    if three: _relabel3(prs,four)
    SUF='  |  Day-3 data pending: figures cover Day-1+2 only'
    for sh in sl.shapes:
        if sh.has_text_frame:
            for pp in sh.text_frame.paragraphs:
                for r in pp.runs:
                    if SUF in r.text: r.text=r.text.replace(SUF,'')
    if three:
        for sh in sl.shapes:
            if sh.has_text_frame and sh.text_frame.text.strip().upper() in ('DAY-1+2+3','3 DAYS CUMULATIVE','DAY-1+2+3+4','4 DAYS CUMULATIVE','4 DAYS CUMULATIVE'):
                r=sh.text_frame.paragraphs[0].runs[0]; r.text='4 DAYS CUMULATIVE' if four else '3 DAYS CUMULATIVE'; r.font.size=Pt(50)
                sh.top=Emu(2150000); sh.height=Emu(1000000)
        msg=_d3_msg(sl,dist,four)
        if msg and not any(sh.name=='Pending note' for sh in sl.shapes):
            nb=sl.shapes.add_textbox(Emu(731520),Emu(3250000),Emu(6700000),Emu(330000)); nb.name='Pending note'
            r=nb.text_frame.paragraphs[0].add_run(); r.text=msg; r.font.size=Pt(14); r.font.bold=True; r.font.name='Calibri'; r.font.color.rgb=RGBColor(0xF5,0xB7,0x4A)
    for sh in list(sl.shapes):
        if sh.name=='Credit': sh._element.getparent().remove(sh._element)
    # layout: first layout with only placeholders other than the slide's current one
    cur=sl.slide_layout
    lay=next(l for l in prs.slide_layouts if l.name!=cur.name and all(s.is_placeholder for s in l.shapes)) if cur.name=='Blank' else cur
    if lay is not cur:
        rel=[r for r in sl.part.rels.values() if r.reltype.endswith('/slideLayout')][0]; rel._target=lay.part
    # navy background on the slide, drop the full-bleed rectangle so the layout shape shows through
    r1=next((s for s in sl.shapes if s.name=='Rectangle 1' and s.left==0 and s.top==0 and s.width>=prs.slide_width-10), None)
    if r1 is not None:
        col=r1.fill.fore_color.rgb
        sl.background.fill.solid(); sl.background.fill.fore_color.rgb=col
        r1._element.getparent().remove(r1._element)
    for sh in sl.shapes:
        if sh.name=='Pending note':
            sh.text_frame.word_wrap=True
            for q in sh.text_frame.paragraphs: q.alignment=PP_ALIGN.LEFT
    for s in list(lay.shapes):
        if s.name=='Credit': s._element.getparent().remove(s._element)
    tb=sl.shapes.add_textbox(Emu(731520),Emu(6330000),Emu(5400000),Emu(380000)); tb.name='Credit'
    tf=tb.text_frame; tf.word_wrap=True
    for a in ('margin_left','margin_right','margin_top','margin_bottom'): setattr(tf,a,0)
    p=tf.paragraphs[0]; p.alignment=PP_ALIGN.LEFT
    r=p.add_run(); r.text='Created by  '; r.font.size=Pt(8); r.font.name='Calibri'; r.font.color.rgb=RGBColor(0x9F,0xD8,0xCB)
    r=p.add_run(); r.text='AZIZ UL HASSAN'; r.font.size=Pt(14); r.font.name='Segoe Script'; r.font.italic=True; r.font.color.rgb=RGBColor(0xFF,0xFF,0xFF)
    p2=tf.add_paragraph(); p2.alignment=PP_ALIGN.LEFT; r=p2.add_run(); r.text='PDA  ·  WHO Kohat Division'; r.font.size=Pt(9); r.font.name='Calibri'; r.font.color.rgb=RGBColor(0x9F,0xD8,0xCB)
    c=tb._element.nvSpPr.cNvSpPr
    for e in c.findall('{%s}spLocks'%A): c.remove(e)
    lk=etree.SubElement(c,'{%s}spLocks'%A)
    for k in LOCKS: lk.set(k,'1')
    el=tb._element; el.getparent().remove(el); lay.shapes._spTree.append(el)
    signature(prs)

def signature(prs):
    """Faded, locked 'Aziz' signature bottom-right on every slide (lives in the layouts; full-bleed background rectangles become slide backgrounds so it shows through)."""
    W,H=prs.slide_width,prs.slide_height
    layouts={}
    for sl in prs.slides:
        for sh in list(sl.shapes):
            if sh.name=='Rectangle 1' and sh.left==0 and sh.top==0 and sh.width>=W-10 and sh.height>=H-10:
                try:
                    if sh.fill.type==1:
                        col=sh.fill.fore_color.rgb; sl.background.fill.solid(); sl.background.fill.fore_color.rgb=col; sh._element.getparent().remove(sh._element)
                except Exception: pass
        layouts[sl.slide_layout.name]=sl.slide_layout
    for lay in layouts.values():
        for s in list(lay.shapes):
            if s.name=='Signature': s._element.getparent().remove(s._element)
        # build via a throw-away slide textbox, then move to the layout
        sl0=prs.slides[0]
        tb=sl0.shapes.add_textbox(Emu(9250000),Emu(6400000),Emu(1700000),Emu(330000)); tb.name='Signature'
        tf=tb.text_frame; tf.word_wrap=True
        for a in ('margin_left','margin_right','margin_top','margin_bottom'): setattr(tf,a,0)
        p=tf.paragraphs[0]; p.alignment=PP_ALIGN.RIGHT
        r=p.add_run(); r.text='Aziz'; r.font.size=Pt(16); r.font.italic=True; r.font.name='Segoe Script'; r.font.color.rgb=RGBColor(0x8A,0x96,0xA3)
        clr=r._r.rPr.find('{%s}solidFill'%A)[0]; al=etree.SubElement(clr,'{%s}alpha'%A); al.set('val','45000')
        c=tb._element.nvSpPr.cNvSpPr
        for e in c.findall('{%s}spLocks'%A): c.remove(e)
        lk=etree.SubElement(c,'{%s}spLocks'%A)
        for k in LOCKS: lk.set(k,'1')
        el=tb._element; el.getparent().remove(el); lay.shapes._spTree.append(el)
