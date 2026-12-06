"""Small drawing helpers on top of python-pptx for the Task Force deck."""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION
from pptx.oxml.ns import qn
from lxml import etree
import copy

def rgb(h):
    h=C.get(h,h) if 'C' in globals() else h
    h=h.lstrip('#'); return RGBColor(int(h[0:2],16),int(h[2:4],16),int(h[4:6],16))
C=dict(ink='1B2B29',muted='5E706D',teal='0B3C3A',teal2='13716A',teal3='1F9A8B',mint='DCEFEA',bg='F3F7F6',white='FFFFFF',
       gold='E3A72F',gold_s='FBF1D9',pass_='1F8A5B',pass_s='DDF1E6',watch='B8800F',watch_s='FBEFD0',fail='C0392B',fail_s='F8DDD9',
       line='D5DEDC',grey='8A9996',sepia='9C5B3A',blue='2F6DB5',blue_s='DCE8F6',violet='6B4FA3')
FONT='Calibri'
W,H=13.333,7.5

class Deck:
    def __init__(s,footer):
        s.p=Presentation(); s.p.slide_width=Inches(W); s.p.slide_height=Inches(H); s.footer=footer; s.n=0
        s.blank=s.p.slide_layouts[6]
    def slide(s): s.n+=1; return s.p.slides.add_slide(s.blank)
    def save(s,path): s.p.save(path)

def rect(sl,x,y,w,h,fill=None,line=None,shape=MSO_SHAPE.RECTANGLE,lw=0.75,shadow=False,radius=None):
    sh=sl.shapes.add_shape(shape,Inches(x),Inches(y),Inches(w),Inches(h))
    if fill: sh.fill.solid(); sh.fill.fore_color.rgb=rgb(fill)
    else: sh.fill.background()
    if line: sh.line.color.rgb=rgb(line); sh.line.width=Pt(lw)
    else: sh.line.fill.background()
    if radius is not None and shape==MSO_SHAPE.ROUNDED_RECTANGLE: sh.adjustments[0]=radius
    if not shadow:
        sp=sh._element.spPr; ef=etree.SubElement(sp,qn('a:effectLst'))
    sh.text_frame.text=''
    return sh

def text(sl,x,y,w,h,t,size=14,bold=False,color='ink',align='l',anchor='t',italic=False,font=FONT,wrap=True,spacing=None,margin=(0,0,0,0)):
    """t may be a string or a list of paragraphs; a paragraph may be a string or a list of (text,{opts}) runs."""
    tb=sl.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h)); tf=tb.text_frame; tf.word_wrap=wrap
    tf.margin_left,tf.margin_top,tf.margin_right,tf.margin_bottom=[Inches(m) for m in margin]
    tf.vertical_anchor={'t':MSO_ANCHOR.TOP,'m':MSO_ANCHOR.MIDDLE,'b':MSO_ANCHOR.BOTTOM}[anchor]
    paras=t if isinstance(t,list) else [t]
    for i,pa in enumerate(paras):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.alignment={'l':PP_ALIGN.LEFT,'c':PP_ALIGN.CENTER,'r':PP_ALIGN.RIGHT}[align]
        if spacing: p.space_after=Pt(spacing)
        runs=pa if isinstance(pa,list) else [(pa,{})]
        for rt,o in runs:
            r=p.add_run(); r.text=rt; f=r.font; f.name=o.get('font',font); f.size=Pt(o.get('size',size)); f.bold=o.get('bold',bold); f.italic=o.get('italic',italic)
            f.color.rgb=rgb(C.get(o.get('color',color),o.get('color',color)))
    return tb

def shape_text(sh,t,size=14,bold=False,color='white',align='c',anchor='m'):
    tf=sh.text_frame; tf.word_wrap=True; tf.margin_left=tf.margin_right=Inches(0.05); tf.margin_top=tf.margin_bottom=Inches(0.02)
    tf.vertical_anchor={'t':MSO_ANCHOR.TOP,'m':MSO_ANCHOR.MIDDLE,'b':MSO_ANCHOR.BOTTOM}[anchor]
    p=tf.paragraphs[0]; p.alignment={'l':PP_ALIGN.LEFT,'c':PP_ALIGN.CENTER,'r':PP_ALIGN.RIGHT}[align]
    r=p.add_run(); r.text=t; r.font.size=Pt(size); r.font.bold=bold; r.font.name=FONT; r.font.color.rgb=rgb(C.get(color,color))

def header(d,sl,title,sub=None,num=None,sec=None,source=None):
    rect(sl,0,0,W,H,C['bg'])
    rect(sl,0,0,W,1.0,C['teal'])
    rect(sl,0,1.0,W,0.05,C['gold'])
    x=0.5
    if num is not None:
        b=rect(sl,0.5,0.22,0.56,0.56,C['gold'],shape=MSO_SHAPE.ROUNDED_RECTANGLE,radius=0.2); shape_text(b,str(num),20,True,'teal'); x=1.25
    text(sl,x,0.14,W-x-0.5,0.5,title,26,True,'white',anchor='m')
    if sub: text(sl,x,0.62,W-x-0.5,0.32,sub,12.5,False,'A9D8CF',anchor='m')
    # footer
    rect(sl,0,H-0.38,W,0.38,C['white']); rect(sl,0,H-0.38,W,0.012,C['line'])
    text(sl,0.5,H-0.36,9,0.34,d.footer,9.5,False,'muted',anchor='m')
    text(sl,W-1.5,H-0.36,1.0,0.34,str(d.n),10.5,True,'teal',align='r',anchor='m')
    if source: text(sl,0.5,H-0.68,W-1.0,0.3,source,10,False,'muted',italic=True,anchor='m')

def callout(sl,x,y,w,h,body,title='Key message',color='gold',size=13):
    bg={'gold':C['gold_s'],'fail':C['fail_s'],'pass':C['pass_s'],'teal':C['mint']}[color]
    bar={'gold':C['gold'],'fail':C['fail'],'pass':C['pass_'],'teal':C['teal2']}[color]
    rect(sl,x,y,w,h,bg); rect(sl,x,y,0.08,h,bar)
    paras=[[(title.upper(),{'size':9.5,'bold':True,'color':bar})]]
    for b in (body if isinstance(body,list) else [body]): paras.append(b)
    text(sl,x+0.22,y+0.07,w-0.35,h-0.12,paras,size,False,'ink',anchor='m',spacing=2)

def card(sl,x,y,w,h,fill='white',line='line'):
    r=rect(sl,x,y,w,h,fill,line,shape=MSO_SHAPE.ROUNDED_RECTANGLE,radius=0.04); return r

def card_title(sl,x,y,w,t,sub=None):
    text(sl,x+0.18,y+0.1,w-0.36,0.32,t,14,True,'teal')
    if sub: text(sl,x+0.18,y+0.4,w-0.36,0.28,sub,11,False,'muted')

def kpi(sl,x,y,w,h,value,label,sub=None,color='teal',tone=None):
    fill={'pass':C['pass_s'],'fail':C['fail_s'],'watch':C['watch_s']}.get(tone,'FFFFFF')
    bar={'pass':C['pass_'],'fail':C['fail'],'watch':C['watch'],None:C['teal3']}[tone]
    card(sl,x,y,w,h,fill); rect(sl,x+0.12,y,w-0.24,0.06,bar)
    vc={'pass':C['pass_'],'fail':C['fail'],'watch':C['watch'],None:C['teal']}[tone]
    vs=min(30,max(18,int(w*13))) 
    text(sl,x+0.1,y+0.14,w-0.2,h*0.5,value,vs,True,vc,align='c',anchor='m')
    text(sl,x+0.1,y+h*0.58,w-0.2,0.3,label,11,True,'ink',align='c',anchor='t')
    if sub: text(sl,x+0.1,y+h*0.58+0.24,w-0.2,h*0.42-0.3,sub,10.5,False,'muted',align='c',anchor='t')

def _cell_border(cell,color=C['line'],bottom=True,w=6350,left=None,right=None,top=None,bot=None):
    tcPr=cell._tc.get_or_add_tcPr()
    for tag in ('a:lnL','a:lnR','a:lnT','a:lnB'):
        for e in tcPr.findall(qn(tag)): tcPr.remove(e)
    def side(tag,spec):
        if spec:
            ln=etree.SubElement(tcPr,qn(tag),w=str(spec[1])); sf=etree.SubElement(ln,qn('a:solidFill')); etree.SubElement(sf,qn('a:srgbClr'),val=spec[0])
        else:
            ln=etree.SubElement(tcPr,qn(tag),w='0'); etree.SubElement(ln,qn('a:noFill'))
    side('a:lnL',left); side('a:lnR',right); side('a:lnT',top)
    if bot: side('a:lnB',bot)
    else:
        ln=etree.SubElement(tcPr,qn('a:lnB'),w=str(w if bottom else 0))
        if bottom: sf=etree.SubElement(ln,qn('a:solidFill')); etree.SubElement(sf,qn('a:srgbClr'),val=color)
        else: etree.SubElement(ln,qn('a:noFill'))
    fills=[e for e in tcPr if e.tag in (qn('a:solidFill'),qn('a:noFill'))]
    for f in fills: tcPr.remove(f); tcPr.append(f)

def table(sl,x,y,w,header_row,rows,widths,row_h=0.34,head_h=0.42,size=11,head_size=10.5,fmt=None,align=None,head_fill='teal',zebra=True,bold_last=False,first_bold=True,groups=None,block_starts=(),col_tint=None,group_fills=None,block_box=None,box_color='0B3C3A',box_w=28575,floor=11):
    size=max(size,floor); head_size=max(head_size,floor-0.5)
    """rows: list of lists of str or (str,{fill,color,bold}) ; widths relative."""
    H0=2 if groups else 1
    nr=len(rows)+H0; nc=len(header_row); tot=sum(widths)
    gs=sl.shapes.add_table(nr,nc,Inches(x),Inches(y),Inches(w),Inches(head_h*H0+row_h*len(rows)))
    tb=gs.table
    tblPr=gs._element.graphic.graphicData.tbl.tblPr
    tblPr.set('firstRow','0'); tblPr.set('bandRow','0')
    sid=tblPr.find(qn('a:tableStyleId'))
    if sid is None: sid=etree.SubElement(tblPr,qn('a:tableStyleId'))
    sid.text='{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
    for i,wd in enumerate(widths): tb.columns[i].width=Inches(w*wd/tot)
    for r in range(H0): tb.rows[r].height=Inches(head_h)
    for r in range(H0,nr): tb.rows[r].height=Inches(row_h)
    align=align or (['l']+['c']*(nc-1))
    BX=(box_color,box_w)
    def sides(r,c):
        L=R=T=B=None
        for s0,e0 in (block_box or []):
            if s0<=c<=e0:
                if c==s0: L=BX
                if c==e0: R=BX
                if r==0: T=BX
                if r==nr-1: B=BX
        return dict(left=L,right=R,top=T,bot=B)
    def setc(cell,val,opts,al,sz,bold,color,fill):
        cell.margin_left=cell.margin_right=Inches(0.07); cell.margin_top=cell.margin_bottom=Inches(0.02)
        cell.vertical_anchor=MSO_ANCHOR.MIDDLE
        tf=cell.text_frame; tf.word_wrap=True; p=tf.paragraphs[0]; p.alignment={'l':PP_ALIGN.LEFT,'c':PP_ALIGN.CENTER,'r':PP_ALIGN.RIGHT}[al]
        for k,line in enumerate(str(val).split('\n')):
            if k: p=tf.add_paragraph(); p.alignment={'l':PP_ALIGN.LEFT,'c':PP_ALIGN.CENTER,'r':PP_ALIGN.RIGHT}[al]
            rn=p.add_run(); rn.text=line; f=rn.font; f.size=Pt(sz); f.bold=bold; f.name=FONT; f.color.rgb=rgb(C.get(color,color))
        if fill: cell.fill.solid(); cell.fill.fore_color.rgb=rgb(C.get(fill,fill))
        else: cell.fill.background()
    if groups:
        c0=0; colg={}
        for gi,(lab,span) in enumerate(groups):
            gf=(group_fills[gi] if group_fills else head_fill)
            for q in range(span): colg[c0+q]=gf
            cell=tb.cell(0,c0); setc(cell,lab,{},'c' if lab else 'l',head_size,True,'white',gf); _cell_border(cell,gf,False,12700,**({**sides(0,c0),'right':sides(0,c0+span-1)['right']} if block_box else {'left':(C['bg'],50800) if c0 in block_starts else None}))
            if span>1:
                for q in range(1,span): _cell_border(tb.cell(0,c0+q),gf,False,12700,**sides(0,c0+q))
                cell.merge(tb.cell(0,c0+span-1))
            if lab:
                gx=x+w*sum(widths[:c0])/tot; gw=w*sum(widths[c0:c0+span])/tot
                rect(sl,gx+gw*0.15,y+head_h-0.05,gw*0.70,0.014,fill='FFFFFF')
            c0+=span
    for c,hv in enumerate(header_row):
        cell=tb.cell(H0-1,c); setc(cell,hv,{},align[c] if c else 'l',head_size,True,'white',colg[c] if groups else head_fill); _cell_border(cell,colg[c] if groups else C['teal'],False,**(sides(H0-1,c) if block_box else {'left':(C['bg'],50800) if c in block_starts else None}))
    for r,row in enumerate(rows,H0):
        last=bold_last and r==nr-1
        for c,v in enumerate(row):
            o={}
            if isinstance(v,tuple): v,o=v
            fill=o.get('fill') or (col_tint[c] if col_tint and col_tint[c] else None) or ('E4EEEC' if last else ('F7FAF9' if (zebra and r%2==0) else 'FFFFFF'))
            cell=tb.cell(r,c); setc(cell,v,o,o.get('align',align[c]),max(o.get('size',size),floor),o.get('bold',last or (first_bold and c==0)),o.get('color','ink'),fill)
            _cell_border(cell,**(sides(r,c) if block_box else {'left':(C['bg'],50800) if c in block_starts else None}))
    return gs

def tone(v,good,watch=None,hi=True):
    """returns fill/colour dict for a traffic light cell."""
    if v is None: return {}
    ok=(v>=good) if hi else (v<=good)
    if ok: return {'fill':C['pass_s'],'color':C['pass_'],'bold':True}
    if watch is not None and ((v>=watch) if hi else (v<=watch)): return {'fill':C['watch_s'],'color':C['watch'],'bold':True}
    return {'fill':C['fail_s'],'color':C['fail'],'bold':True}

def bar_chart(sl,x,y,w,h,cats,series,colors,kind='col',stacked=False,fmt='0%',vmin=None,vmax=None,major=None,legend=True,labels=True,lsize=10,gap=55,overlap=None,font=11,label_color=None,title=None):
    lsize=max(lsize,10); font=max(font,10)
    cd=CategoryChartData(); cd.categories=cats
    for n,v in series: cd.add_series(n,v)
    t={('col',False):XL_CHART_TYPE.COLUMN_CLUSTERED,('col',True):XL_CHART_TYPE.COLUMN_STACKED,('bar',False):XL_CHART_TYPE.BAR_CLUSTERED,('bar',True):XL_CHART_TYPE.BAR_STACKED}[(kind,stacked)]
    gf=sl.shapes.add_chart(t,Inches(x),Inches(y),Inches(w),Inches(h),cd); ch=gf.chart
    ch.font.size=Pt(font); ch.font.name=FONT; ch.font.color.rgb=rgb(C['ink'])
    ch.has_title=False
    ch.has_legend=legend and len(series)>1
    if ch.has_legend: ch.legend.position=XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout=False; ch.legend.font.size=Pt(font)
    pl=ch.plots[0]; pl.gap_width=gap
    if overlap is not None: pl.overlap=overlap
    elif stacked: pl.overlap=100
    for i,s in enumerate(pl.series):
        s.format.fill.solid(); s.format.fill.fore_color.rgb=rgb(colors[i%len(colors)]); s.invert_if_negative=False
    if labels:
        pl.has_data_labels=True; dl=pl.data_labels; dl.number_format=fmt; dl.number_format_is_linked=False; dl.font.size=Pt(lsize); dl.font.bold=True
        if stacked:
            dl.position=XL_LABEL_POSITION.CENTER; dl.font.color.rgb=rgb('FFFFFF')
        else: dl.position=XL_LABEL_POSITION.OUTSIDE_END
    va=ch.value_axis; va.has_major_gridlines=True; va.major_gridlines.format.line.color.rgb=rgb('E3EAE8'); va.format.line.fill.background()
    va.tick_labels.font.size=Pt(font-1); va.tick_labels.font.color.rgb=rgb(C['muted']); va.tick_labels.number_format=fmt; va.tick_labels.number_format_is_linked=False
    if vmin is not None: va.minimum_scale=vmin
    if vmax is not None: va.maximum_scale=vmax
    if major: va.major_unit=major
    ca=ch.category_axis; ca.tick_labels.font.size=Pt(font); ca.format.line.color.rgb=rgb(C['line']); ca.has_major_gridlines=False
    if kind=='bar': ca.reverse_order=True; va.tick_label_position=XL_TICK_LABEL_POSITION.HIGH if False else va.tick_label_position
    return ch

def point_colors(ch,series_idx,colors):
    s=ch.plots[0].series[series_idx]
    for i,c in enumerate(colors):
        pt=s.points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb=rgb(c)


def blink(sl,shape,dur=600):
    """PowerPoint emphasis animation: the shape fades in and out repeatedly, starting when the slide opens."""
    sid=shape.shape_id
    xml=f'''<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="5" presetID="35" presetClass="emph" presetSubtype="0" repeatCount="indefinite" fill="hold" nodeType="afterEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:animEffect transition="out" filter="fade"><p:cBhvr><p:cTn id="6" dur="{dur}" autoRev="1"/><p:tgtEl><p:spTgt spid="{sid}"/></p:tgtEl></p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'''
    sl._element.append(etree.fromstring(xml))
