import math
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
rgb=RGBColor.from_string
GREEN='1E8449';RED='C0392B';NAVY='122B45';TEAL='0E6B62';GREY='5F6B7A'

def _style(ch,fs):
    ch.font.size=Pt(fs); ch.font.name='Calibri'; ch.font.color.rgb=rgb('1F2A37')

def hbar(sl,x,y,w,h,cats,vals,colors,fmt='0.0"%"',axmax=None,fs=12,gap=45):
    cd=CategoryChartData(); cd.categories=[str(c) for c in cats]; cd.add_series('v',vals)
    gf=sl.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED,Emu(x),Emu(y),Emu(w),Emu(h),cd); gf.name='NEWCHART'; ch=gf.chart
    ch.has_legend=False; ch.has_title=False; _style(ch,fs)
    ca=ch.category_axis; ca.reverse_order=True; ca.format.line.color.rgb=rgb('9AA5B1'); ca.tick_labels.font.size=Pt(fs); ca.has_major_gridlines=False
    va=ch.value_axis; va.minimum_scale=0
    if axmax: va.maximum_scale=axmax
    va.has_major_gridlines=False; va.visible=False
    pl=ch.plots[0]; pl.gap_width=gap; pl.vary_by_categories=False
    pl.has_data_labels=True; dl=pl.data_labels; dl.number_format=fmt; dl.number_format_is_linked=False; dl.position=XL_LABEL_POSITION.OUTSIDE_END; dl.font.size=Pt(fs); dl.font.bold=True
    ser=pl.series[0]
    for i,c in enumerate(colors):
        pt=ser.points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb=rgb(c)
    return ch

def multi(sl,x,y,w,h,cats,series,colors,kind='bar',fmt='0"%"',fs=12,axmax=None,stacked=False,legend=True,gap=60,overlap=None):
    cd=CategoryChartData(); cd.categories=[str(c) for c in cats]
    for n,v in series: cd.add_series(n,v)
    t={('bar',False):XL_CHART_TYPE.BAR_CLUSTERED,('col',False):XL_CHART_TYPE.COLUMN_CLUSTERED,('col',True):XL_CHART_TYPE.COLUMN_STACKED,('bar',True):XL_CHART_TYPE.BAR_STACKED}[(kind,stacked)]
    gf=sl.shapes.add_chart(t,Emu(x),Emu(y),Emu(w),Emu(h),cd); gf.name='NEWCHART'; ch=gf.chart; _style(ch,fs); ch.has_title=False
    ch.has_legend=legend
    if legend: ch.legend.position=XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout=False; ch.legend.font.size=Pt(fs)
    ca=ch.category_axis; ca.tick_labels.font.size=Pt(fs); ca.has_major_gridlines=False; ca.format.line.color.rgb=rgb('9AA5B1')
    if kind=='bar': ca.reverse_order=True
    va=ch.value_axis; va.minimum_scale=0; va.has_major_gridlines=False; va.visible=False
    if axmax: va.maximum_scale=axmax
    pl=ch.plots[0]; pl.gap_width=gap
    if overlap is not None: pl.overlap=overlap
    pl.has_data_labels=True; dl=pl.data_labels; dl.number_format=fmt; dl.number_format_is_linked=False; dl.font.size=Pt(fs); dl.font.bold=True
    if not stacked: dl.position=XL_LABEL_POSITION.OUTSIDE_END
    else: dl.position=XL_LABEL_POSITION.CENTER; dl.font.color.rgb=rgb('FFFFFF')
    for s_,c in zip(pl.series,colors): s_.format.fill.solid(); s_.format.fill.fore_color.rgb=rgb(c)
    return ch

def box(sl,x,y,w,h,text,fill,color,sz=16,bold=True,align=PP_ALIGN.LEFT):
    s=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,Emu(x),Emu(y),Emu(w),Emu(h)); s.fill.solid(); s.fill.fore_color.rgb=rgb(fill); s.line.fill.background(); s.shadow.inherit=False
    tf=s.text_frame; tf.word_wrap=True; tf.vertical_anchor=MSO_ANCHOR.MIDDLE
    tf.margin_left=tf.margin_right=Emu(110000)
    p=tf.paragraphs[0]; p.alignment=align; r=p.add_run(); r.text=text; r.font.size=Pt(sz); r.font.bold=bold; r.font.name='Calibri'; r.font.color.rgb=rgb(color)
    return s

def issues_panel(sl,x,y,w,h,title,items,sz=13):
    """items: [(text,'bad'|'good'|'info')]"""
    s=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,Emu(x),Emu(y),Emu(w),Emu(h)); s.fill.solid(); s.fill.fore_color.rgb=rgb('FDF3F2'); s.line.color.rgb=rgb('E6A19A'); s.shadow.inherit=False
    tf=s.text_frame; tf.word_wrap=True; tf.vertical_anchor=MSO_ANCHOR.TOP
    tf.margin_left=tf.margin_right=Emu(130000); tf.margin_top=Emu(90000)
    p=tf.paragraphs[0]; p.alignment=PP_ALIGN.LEFT; r=p.add_run(); r.text=title; r.font.size=Pt(sz+3); r.font.bold=True; r.font.name='Calibri'; r.font.color.rgb=rgb(RED)
    for t,k in items:
        p=tf.add_paragraph(); p.alignment=PP_ALIGN.LEFT; p.space_before=Pt(7)
        sym,col={'bad':('▲ ',RED),'good':('✓ ',GREEN),'info':('• ',NAVY)}[k]
        r=p.add_run(); r.text=sym; r.font.size=Pt(sz); r.font.bold=True; r.font.name='Calibri'; r.font.color.rgb=rgb(col)
        r=p.add_run(); r.text=t; r.font.size=Pt(sz); r.font.name='Calibri'; r.font.color.rgb=rgb('1F2A37')
    return s

def chunks(n,cap=20,per_slide=2):
    """-> list of slides, each a list of (start,end) chart slices"""
    nch=max(1,math.ceil(n/cap)); per=math.ceil(n/nch)
    sl=[(i*per,min(n,(i+1)*per)) for i in range(nch)]
    return [sl[i:i+per_slide] for i in range(0,nch,per_slide)]

def uc_chart_slide(sl,items,thr,fs=12,axmax=115,fmt='0.0"%"',top=1620000,bottom=6200000):
    """items: [(name,val)] sorted; draws 1 or 2 charts"""
    return None

def stack100(sl,x,y,w,h,cats,ach,notach,fs=12,gap=45,labs=None,names=('Achieved the benchmark','Did not achieve')):
    """horizontal 100% stacked bar: achieved (green) + not achieved (red); zero segments unlabeled.
    labs=(list_a,list_b) gives custom label text per bar (e.g. '32% (6 of 19)')"""
    ch=multi(sl,x,y,w,h,cats,[(names[0],ach),(names[1],notach)],[GREEN,RED],kind='bar',fmt='0"%";;',fs=fs,axmax=100,stacked=True,legend=True,gap=gap)
    if labs:
        for s_,L,V in zip(ch.plots[0].series,labs,(ach,notach)):
            for i,t in enumerate(L):
                dl=s_.points[i].data_label; tf=dl.text_frame
                if V[i] and V[i]<25 and ' (' in t:
                    t=t.split(' (')[0]+'\n('+t.split(' (')[1].split(' of ')[0].rstrip(')')+')'
                tf.text=t if V[i] else ''
                for p in tf.paragraphs:
                    for r in p.runs: r.font.size=Pt(fs); r.font.bold=True; r.font.color.rgb=rgb('FFFFFF'); r.font.name='Calibri'
                dl.position=XL_LABEL_POSITION.CENTER
    return ch
