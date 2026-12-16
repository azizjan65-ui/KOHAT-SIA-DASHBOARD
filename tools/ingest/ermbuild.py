import sys,io,base64,copy,re,json,collections
sys.path.insert(0,'/home/claude')
from icmlib import *
from pptx import Presentation
from pptx.util import Emu,Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN,MSO_ANCHOR
from pptx.chart.data import CategoryChartData

REPO='/home/claude/kohat-sia-dashboard/'
EXTRA={}; NMX={}
CAMP='NID Dec 2026'
import os as _os
CMPS=_os.environ.get('ERMCMP','sep-nov'); CSEL=[c for c in ('sep','nov') if c in CMPS.split('-')]
SFX='' if CSEL==['sep','nov'] else '_'+'-'.join(CSEL)
PREV=[f'SNID {c.title()}' for c in CSEL]
import os
DAY=os.environ.get('ERMDAY','1')
if DAY=='all':
    import csv as _csv,glob as _gl
    DAY=''.join(sorted({r_['Cday'] for r_ in _csv.DictReader(open('/mnt/user-data/uploads/Kohat Div Dashboard/Campaign Coverages/Export_tbl_controlroom NID Dec 2026.csv',encoding='utf-8-sig')) if r_.get('TimeStamp')}))
DSET=set(DAY); DAYI={int(c) for c in DAY}; DAYTXT='Day-'+'+'.join(sorted(DAY)) if len(DAY)>1 else 'Day-'+DAY
_WD=['Saturday','Sunday','Monday','Tuesday','Wednesday']
_dn=sorted(int(c) for c in DAY); _a,_b=_dn[0],_dn[-1]
if len(_dn)==1: DAYLBL=f'{11+_a} Dec 2026'; DAYLONG=f'{_WD[_a-1]}, {11+_a} December 2026'
else: DAYLBL=f'{11+_a}-{11+_b} Dec 2026'; DAYLONG=f'{11+_a}-{11+_b} December 2026 (cumulative)'
DISTS=['HANGU','KARAK','KOHAT','KURRAM','ORAKZAI']
NAVY='122B45';TEAL='0E6B62';GREEN='1E8449';RED='C0392B'
def norm(s): return re.sub(r'[^A-Z0-9]','',(s or '').upper())

# ---------- data ----------
dec_icm=load('/tmp/nd/ICM NID DEC*/*.csv'); nov_icm=load('/tmp/nv/ICM SNID*/*.csv')
dec_aic=load('/tmp/nd/ICM AIC*/*.csv'); dec_team=load('/tmp/nd/ICM Team*/*.csv')
dec_icm=[x for x in dec_icm if x['g1_dayofwork'] in DSET]; nov_icm=[x for x in nov_icm if x['g1_dayofwork'] in DSET]
PSET={max(DAY)} if len(DAY)>1 else DSET
dec_aic=[x for x in dec_aic if x['g1_Cday'] in PSET]; dec_team=[x for x in dec_team if x['g1_day'] in PSET]
s=open(REPO+'index.html',encoding='utf-8').read();i=s.find('const DATA=')+11;DATA,_=json.JSONDecoder().raw_decode(s[i:])
UCDISP={}  # (dist,norm)->display
UCLIST=collections.defaultdict(dict)
for x in DATA['uc']:
    if x['r']=='SNID Nov 2026':
        UCDISP[(x['d'],norm(x['u']))]=x['u']; UCLIST[x['d']][norm(x['u'])]=(x['u'],x['t'])
def ucname(d,raw): return UCDISP.get((d,norm(raw)),raw.title())

def _d3_pending():
    if '3' not in DSET: return False
    try:
        import csv,glob
        f=glob.glob('/mnt/user-data/uploads/Kohat Div Dashboard/Campaign Coverages/Export_tbl_controlroom NID Dec 2026.csv')[0]
        return not any(x['Cday']=='3' and x['District'] in('HANGU','KARAK','KOHAT','KURRAM','ORAKZAI') for x in csv.DictReader(open(f,encoding='utf-8-sig')))
    except Exception: return True
def relabel(prs):
    if DAY=='1': return
    def fx(tf):
        for p in tf.paragraphs:
            for r in p.runs:
                t=r.text
                if re.search(r'Day-1|DAY-1|Day 1',t): r.text=re.sub(r'Day 1(?!\d)',DAYTXT.replace('-',' '),re.sub(r'DAY-1(?![+\d])',DAYTXT.upper(),re.sub(r'Day-1(?![+\d])',DAYTXT,t)))
    def walk(shs):
        for sh in shs:
            if sh.shape_type==6: walk(sh.shapes)
            if sh.has_text_frame: fx(sh.text_frame)
            if getattr(sh,'has_table',False) and sh.has_table:
                for r in sh.table.rows:
                    for c in r.cells: fx(c.text_frame)
    for sl in prs.slides:
        if len(DAY)>1 and any(sh.has_text_frame and sh.text_frame.text.strip().startswith('PART 3') for sh in sl.shapes):
            DT=DAYTXT; globals()['DAYTXT']='Day-'+max(DAY)
            walk(sl.shapes); globals()['DAYTXT']=DT
        else: walk(sl.shapes)
def D(rows,d,key='district_name'): return rows if d=='ALL' else [x for x in rows if x[key]==d]
def DN(d): return 'Kohat Division' if d=='ALL' else d.title()
def fmt(v): return f"{int(round(v)):,}"
def pct(a,b,dp=0): return '' if not b else f"{100*a/b:.{dp}f}%"

# ---------- pptx helpers ----------
def load_deck(d): return Presentation(io.BytesIO(base64.b64decode(open(f"{REPO}decks/{'KOHAT' if d=='ALL' else d}_d1_ess.pptx.txt").read())))
def set_tf(tf,text):
    ps=tf.paragraphs; r=None
    for p in ps:
        if p.runs: r=p.runs[0]; break
    if r is None: tf.text=text; return
    r.text=text
    for rr in list(r._r.getparent()):
        pass
    # remove other runs/paragraphs
    p0=r._r.getparent()
    for rr in p0.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}r')[1:]: p0.remove(rr)
    body=p0.getparent()
    for p in body.findall('{http://schemas.openxmlformats.org/drawingml/2006/main}p'):
        if p is not p0: body.remove(p)
def replace_all(sl,pairs):
    for sh in sl.shapes:
        tfs=[]
        if sh.has_text_frame: tfs.append(sh.text_frame)
        if getattr(sh,'has_table',False) and sh.has_table:
            for r in sh.table.rows:
                for c in r.cells: tfs.append(c.text_frame)
        for tf in tfs:
            for p in tf.paragraphs:
                for r in p.runs:
                    t=r.text
                    for a,b in pairs: t=t.replace(a,b)
                    if t!=r.text: r.text=t
def shape_by_text(sl,pat):
    for sh in sl.shapes:
        if sh.has_text_frame and re.search(pat,sh.text_frame.text): return sh
def cell_set(cell,text,color=None,fill=None,bold=None):
    tf=cell.text_frame; set_tf(tf,text)
    r=[r for p in tf.paragraphs for r in p.runs]
    if r:
        if color: r[0].font.color.rgb=RGBColor.from_string(color)
        if bold is not None: r[0].font.bold=bold
    if fill:
        cell.fill.solid(); cell.fill.fore_color.rgb=RGBColor.from_string(fill)

def new_slide(prs,tmpl,title,sub,part,dist,pg=0):
    sl=prs.slides.add_slide(tmpl.slide_layout)
    for sh in list(sl.shapes): sh._element.getparent().remove(sh._element)
    for sh in list(tmpl.shapes)[:8]: sl.shapes._spTree.append(copy.deepcopy(sh._element))
    sh=list(sl.shapes)
    set_tf(sh[2].text_frame,title); set_tf(sh[3].text_frame,sub); set_tf(sh[4].text_frame,part)
    set_tf(sh[5].text_frame,f'ERM {DAYTXT.upper()} · {DAYLBL}'); set_tf(sh[6].text_frame,f'{dist.title()} · {CAMP} · End-of-day review'); set_tf(sh[7].text_frame,str(pg))
    return sl
def tb(sl,x,y,w,h,text,sz=11,bold=False,color='5F6B7A',align=PP_ALIGN.LEFT):
    t=sl.shapes.add_textbox(Emu(x),Emu(y),Emu(w),Emu(h)); tf=t.text_frame; tf.word_wrap=True
    p=tf.paragraphs[0]; p.alignment=align; r=p.add_run(); r.text=text; r.font.size=Pt(sz); r.font.bold=bold; r.font.name='Calibri'; r.font.color.rgb=RGBColor.from_string(color); return t
def add_table(sl,header,rows,colw,top=1188720,rowh=300000,sz=11,cellfn=None,left=457200):
    nr=len(rows)+1; nc=len(header)
    gf=sl.shapes.add_table(nr,nc,Emu(left),Emu(top),Emu(sum(colw)),Emu(rowh*nr)); t=gf.table
    tblPr=gf._element.graphic.graphicData.tbl.tblPr; tblPr.set('firstRow','0'); tblPr.set('bandRow','0')
    for j,w in enumerate(colw): t.columns[j].width=Emu(w)
    for i in range(nr): t.rows[i].height=Emu(rowh)
    def put(c,text,fill,color,bold,al):
        c.fill.solid(); c.fill.fore_color.rgb=RGBColor.from_string(fill)
        c.margin_left=c.margin_right=Emu(73152); c.margin_top=c.margin_bottom=Emu(18288); c.vertical_anchor=MSO_ANCHOR.MIDDLE
        tf=c.text_frame; p=tf.paragraphs[0]; p.alignment=al; r=p.add_run(); r.text=str(text); r.font.size=Pt(sz); r.font.bold=bold; r.font.name='Calibri'; r.font.color.rgb=RGBColor.from_string(color)
    for j,h in enumerate(header): put(t.cell(0,j),h,NAVY,'FFFFFF',True,PP_ALIGN.LEFT if j<2 else PP_ALIGN.CENTER)
    for i,row in enumerate(rows,1):
        base='F3F6F9' if i%2 else 'FFFFFF'
        for j,v in enumerate(row):
            fill,color,bold=base,'1F2A37',False
            if cellfn:
                o=cellfn(i-1,j,v)
                if o: fill,color,bold=o.get('fill',fill),o.get('color',color),o.get('bold',bold)
            put(t.cell(i,j),v,fill,color,bold,PP_ALIGN.LEFT if j<2 else PP_ALIGN.CENTER)
    return t

def recolor_chart(chart,cats,vals,thr,pctfmt=True):
    cd=CategoryChartData(); cd.categories=cats; cd.add_series('v',vals); chart.replace_data(cd)
    ser=chart.plots[0].series[0]
    x=ser._element
    for dpt in x.findall('{http://schemas.openxmlformats.org/drawingml/2006/chart}dPt'): x.remove(dpt)
    for i,v in enumerate(vals):
        pt=ser.points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb=RGBColor.from_string(GREEN if v>=(thr[i] if isinstance(thr,(list,tuple)) else thr) else RED)

def drop_slides(prs,idxs):
    lst=prs.slides._sldIdLst; ids=list(lst)
    for i in sorted(idxs,reverse=True):
        prs.part.drop_rel(ids[i].rId); lst.remove(ids[i])
def reorder(prs,slides):
    lst=prs.slides._sldIdLst; m={}
    for sid in list(lst): m[prs.part.related_part(sid.rId).slide.slide_id if False else sid.id]=sid
    byslide={}
    for sid in list(lst): byslide[prs.part.related_part(sid.rId)]=sid
    els=[byslide[s.part] for s in slides]
    for sid in list(lst): lst.remove(sid)
    for e in els: lst.append(e)

# ---------- old-deck table extraction ----------
def old_table(prs,n,col):  # returns {(tehsil,uc):value}
    out={}
    for sh in prs.slides[n-1].shapes:
        if sh.has_table:
            for r in list(sh.table.rows)[1:]:
                c=[x.text for x in r.cells]; out[norm(c[1])]=(c[0],c[1],c[col])
    return out

def bench_cell(ok): return {'fill':'D5F0DD' if ok else 'F8D7D3','color':GREEN if ok else RED,'bold':True}

def build(d):
    prs=load_deck(d); T=prs.slides
    sl0=list(T)
    def F(pat):
        for x in sl0:
            tx=' '.join(sh.text_frame.text for sh in x.shapes if sh.has_text_frame)
            if re.search(pat,tx): return x
        raise Exception('no slide '+pat)
    sl={0:sl0[0],1:sl0[1],2:F(r'Summary of HH and other'),3:F(r'Summary of missed children'),12:F(r'Independent campaign monitoring'),13:F(r'Summary of ICM performance'),14:F(r'Breakdown of missed children during ICM'),
        15:F(r'ICM recall by UC'),23:F(r'AIC monitoring and team monitoring: supervision'),24:F(r'AIC monitoring: indicators ranked'),29:F(r'Team monitoring: indicators ranked'),35:F(r'Key points and action list')}
    pairs=[('SNID Nov 2026',CAMP),('02 Nov 2026',DAYLBL),('Monday, 2 November 2026',DAYLONG),('SNID May and SNID Sep','SNID Sep and SNID Nov'),('Independent campaign monitoring','Intra-campaign monitoring')]
    for s_ in sl0: replace_all(s_,pairs)
    hdr=sl[13]   # template header slide
    dn=DN(d)
    di=D(dec_icm,d); ni=D(nov_icm,d); S=icm_stats(di); N=icm_stats(ni)
    SS=icm_stats(D([x for x in load('/tmp/icx/ICM SNID Sep 2026/*.csv') if x['g1_dayofwork'] in DSET],d)) if DAY!='1' else None
    # ---- old values for Sep column ----
    oldsum={}
    for sh in sl[13].shapes:
        if sh.has_table:
            for r in sh.table.rows[1:] if False else list(sh.table.rows)[1:]:
                c=[x.text for x in r.cells]; oldsum[c[1]]=c
    oldbrk={}
    for sh in sl[14].shapes:
        if sh.has_table:
            for r in list(sh.table.rows)[1:]:
                c=[x.text for x in r.cells]; oldbrk[(c[0] or '')+'|'+c[1]]=c
    # ---- slide 14: ICM summary ----
    dec14={'Total clusters taken':fmt(S['cl']),'Total children checked':fmt(S['ch']),'Total vaccinated children':fmt(S['vac']),'Total missed':fmt(S['miss']),
      '% on recall':pct(S['vac'],S['ch']),'Seen %':pct(S['fm'],S['seen']),'Missed (team did not visit house)':fmt(S['nt']),'Team visited but missed child (TVBMC)':fmt(S['tv']),'Fake finger marking (FFM)':fmt(S['ffm'])}
    nov14={'Total clusters taken':fmt(N['cl']),'Total children checked':fmt(N['ch']),'Total vaccinated children':fmt(N['vac']),'Total missed':fmt(N['miss']),
      '% on recall':pct(N['vac'],N['ch']),'Seen %':pct(N['fm'],N['seen']),'Missed (team did not visit house)':fmt(N['nt']),'Team visited but missed child (TVBMC)':fmt(N['tv']),'Fake finger marking (FFM)':fmt(N['ffm'])}
    for sh in sl[13].shapes:
        if sh.has_table:
            t=sh.table
            for j,h in enumerate(['SNID Sep','SNID Nov','NID Dec']): cell_set(t.cell(0,2+j),h)
            for r in list(t.rows)[1:]:
                k=r.cells[1].text
                sep=r.cells[3].text
                if SS: sep={'Total clusters taken':fmt(SS['cl']),'Total children checked':fmt(SS['ch']),'Total vaccinated children':fmt(SS['vac']),'Total missed':fmt(SS['miss']),'% on recall':pct(SS['vac'],SS['ch']),'Seen %':pct(SS['fm'],SS['seen']),'Missed (team did not visit house)':fmt(SS['nt']),'Team visited but missed child (TVBMC)':fmt(SS['tv']),'Fake finger marking (FFM)':fmt(SS['ffm'])}[k]
                cell_set(r.cells[2],sep); cell_set(r.cells[3],nov14[k]); cell_set(r.cells[4],dec14[k])
                v=dec14[k]
                ok=None
                if k=='% on recall': ok=S['ch'] and S['vac']/S['ch']>=.9
                elif k=='Seen %': ok=S['seen'] and S['fm']/S['seen']>=.9
                elif k.startswith('Missed (team') : ok=S['nt']==0
                elif k.startswith('Team visited'): ok=S['tv']==0
                elif k.startswith('Fake'): ok=S['ffm']==0
                if ok is not None: cell_set(r.cells[4],v,fill='D5F0DD' if ok else 'F8D7D3',color=GREEN if ok else RED,bold=True)
                else: cell_set(r.cells[4],v)
                # nov col recolor neutral
                for cc in (2,3):  # colour Sep and Nov by the same benchmark as Dec
                    tx=r.cells[cc].text.replace(',','').replace('%','').strip()
                    try: val=float(tx)
                    except: continue
                    if k in('% on recall','Seen %'): okc=val>=90
                    elif k.startswith(('Missed (team','Team visited','Fake')): okc=val==0
                    else: continue
                    cell_set(r.cells[cc],r.cells[cc].text,fill='D5F0DD' if okc else 'F8D7D3',color=GREEN if okc else RED,bold=True)
    # ---- slide 15: breakdown ----
    def brk(S_):
        m=S_['miss']
        return {'Total missed|Total missed':fmt(m),'Team did not visit the house|Total NT reported':fmt(S_['nt']),'|% of NT':pct(S_['nt'],m,1),'TVBMC|Total TVBMC reported':fmt(S_['tv']),'|% of TVBMC':pct(S_['tv'],m,1),
          'NA|Total NA reported':fmt(S_['na']),'|% of NA':pct(S_['na'],m,1),'Refusals|Total refusals reported':fmt(S_['ref']),'|% of refusals':pct(S_['ref'],m,1)}
    b_dec=brk(S);b_nov=brk(N)
    for sh in sl[14].shapes:
        if sh.has_table:
            t=sh.table
            for j,h in enumerate(['SNID Sep','SNID Nov','NID Dec']): cell_set(t.cell(0,2+j),h)
            cat=''
            for r in list(t.rows)[1:]:
                c=r.cells[0].text
                if c: cat=c
                k=(c or '')+'|'+r.cells[1].text if c else '|'+r.cells[1].text
                k2=k if k in b_dec else (cat+'|'+r.cells[1].text)
                if k2 not in b_dec: k2='|'+r.cells[1].text
                cell_set(r.cells[2],brk(SS)[k2] if SS else r.cells[3].text); cell_set(r.cells[3],b_nov[k2]); cell_set(r.cells[4],b_dec[k2])
    # ---- breakdown slide: widen rows, highlight issues, add issues panel ----
    def _num(t):
        try: return float(t.replace(',','').replace('%','').strip())
        except: return None
    for sh in sl[14].shapes:
        if sh.has_table:
            t=sh.table; wd=[1650000,2500000,1050000,1050000,1150000]
            for j,w_ in enumerate(wd): t.columns[j].width=Emu(w_)
            sh.width=Emu(sum(wd))
            for r in t.rows: r.height=Emu(440000)
            for r in list(t.rows)[1:]:
                lab=r.cells[1].text.strip(); vals=[_num(r.cells[j].text) for j in (2,3,4)]
                if lab=='Total NT reported':
                    for j,v_ in zip((2,3,4),vals):
                        if v_ is not None: cell_set(r.cells[j],r.cells[j].text,fill='D5F0DD' if v_==0 else 'F8D7D3',color=GREEN if v_==0 else RED,bold=True)
                elif lab.startswith('%') and vals[1] is not None and vals[2] is not None:
                    if vals[2]>vals[1]: cell_set(r.cells[4],r.cells[4].text+' ▲',fill='F8D7D3',color=RED,bold=True)
                    elif vals[2]<vals[1]: cell_set(r.cells[4],r.cells[4].text+' ▼',fill='D5F0DD',color=GREEN,bold=True)
    import charts as _ch
    def sh_(S_): return 100*S_['tv']/S_['miss'] if S_['miss'] else 0
    if 'nov' in CSEL: BL,BLN=N,'Nov'
    else: BL,BLN=icm_stats(D([x for x in load('/tmp/icx/ICM SNID Sep 2026/*.csv') if x['g1_dayofwork'] in DSET],d)),'Sep'
    its=[]
    if S['nt']>0: its.append((f"{S['nt']:,.0f} children were missed because the team did not visit the house (NT). The target is zero.",'bad'))
    else: its.append(('No house was skipped by the teams (NT = 0).','good'))
    for lab_,k_ in (('TVBMC (team visited but missed the child)','tv'),('Children away (NA)','na'),('Refusals','ref')):
        a_=100*S[k_]/S['miss'] if S['miss'] else 0; b_=100*BL[k_]/BL['miss'] if BL['miss'] else 0
        up=a_>b_+0.05
        its.append((f"{lab_}: {S[k_]:,.0f} children = {a_:.1f}% of missed (SNID {BLN} {b_:.1f}%)"+(f' – higher than {BLN}.' if up else f' – not higher than {BLN}.'),'bad' if up else 'good'))
    its.append((f"Total missed in ICM: {S['miss']:,.0f} (SNID {BLN} {BL['miss']:,.0f}).",'info'))
    _ch.issues_panel(sl[14],8420000,1188720,3300000,4400000,'Issues to discuss',its,13)
    # ---- slide 16: recall by UC ----
    byuc=collections.defaultdict(list)
    for x in di: byuc[x['uc_name']].append(x)
    ucrec=sorted([(ucname(d,u),100*icm_stats(v)['vac']/max(1,icm_stats(v)['ch']),icm_stats(v)) for u,v in byuc.items()],key=lambda a:a[1])
    half=len(ucrec)//2
    worst=ucrec[:half]; best=ucrec[half:]
    charts=[sh for sh in sl[15].shapes if sh.has_chart]
    # template: chart A (first) = best half ; chart B = worst half
    if len(ucrec)>0:
        recolor_chart(charts[0].chart,[a[0][:22] for a in best],[round(a[1],1) for a in best],90)
        recolor_chart(charts[1].chart,[a[0][:22] for a in worst],[round(a[1],1) for a in worst],90)
    replace_all(sl[15],[('· Day-1 · 21 UCs',f'· Day-1 · {len(ucrec)} UCs')])
    for sh in sl[15].shapes:
        if sh.has_text_frame and re.search(r'· Day-1 · \d+ UCs',sh.text_frame.text):
            set_tf(sh.text_frame,f'{CAMP} · Day-1 · {len(ucrec)} UCs')
    # ---- recall by UC: full-slide charts ----
    import charts as _ch2
    ritems=[(a[0],round(a[1],1)) for a in sorted(ucrec,key=lambda a:-a[1])]
    RECALL=[]
    if d=='ALL':
        _it=[]
        for _dd in DISTS:
            _st=icm_stats(D(dec_icm,_dd))
            if _st['ch']: _it.append((_dd.title(),round(100*_st['vac']/_st['ch'],1)))
        _it.sort(key=lambda a:-a[1]); _st=icm_stats(dec_icm if DAY!='x' else dec_icm); _tot=round(100*_st['vac']/max(1,_st['ch']),1)
        s_=new_slide(prs,hdr,'ICM recall by district, best to worst · Day-1',f'{CAMP} · Day-1 · {len(_it)} districts','PART 2 · ICM',dn)
        _nb=sum(1 for a in _it if a[1]<90)
        _ch2.box(s_,457200,1130000,11270000,430000,f'Kohat Division {_tot}% · {_nb} of {len(_it)} districts below the 90% ICM recall benchmark','F8D7D3' if _nb else 'D5F0DD',RED if _nb else GREEN,15)
        _its=_it+[('Division',_tot)]
        _ch2.hbar(s_,457200,1640000,11270000,4500000,[p[0] for p in _its],[p[1] for p in _its],[GREEN if p[1]>=90 else RED for p in _its],axmax=115,fs=14,gap=40)
        tb(s_,457200,6260000,11200000,300000,'Green meets the 90% ICM recall benchmark, red is below.',11)
        RECALL.append(s_); ritems=None
    if ritems:
        rpages=_ch2.chunks(len(ritems),20,2); nbel=sum(1 for a in ritems if a[1]<90)
        for pi,pg in enumerate(rpages,1):
            s_=new_slide(prs,hdr,'ICM recall by UC, best to worst'+(f' ({pi}/{len(rpages)})' if len(rpages)>1 else '')+' · Day-1',f'{CAMP} · Day-1 · {len(ritems)} UCs','PART 2 · ICM',dn)
            lowu=ritems[-1]
            _ch2.box(s_,457200,1130000,11270000,430000,f'{nbel} of {len(ritems)} UCs are below the 90% ICM recall benchmark · lowest: {lowu[0]} {lowu[1]:.1f}%','F8D7D3' if nbel else 'D5F0DD',RED if nbel else GREEN,15)
            for ci,(a_,b_) in enumerate(pg):
                part=ritems[a_:b_]; w_=11270000 if len(pg)==1 else 5560000
                _ch2.hbar(s_,457200+ci*5710000,1640000,w_,4560000,[p[0][:24] for p in part],[p[1] for p in part],[GREEN if p[1]>=90 else RED for p in part],axmax=115,fs=13 if max(b-a for a,b in pg)<=15 else 12,gap=40)
            tb(s_,457200,6260000,11200000,300000,'Green meets the 90% ICM recall benchmark, red is below.',11)
            RECALL.append(s_)
    EXTRA[d]=RECALL
    # ---- new slides ----
    new=[]
    # tehsil table
    teh=collections.defaultdict(lambda:[0,0])
    ucteh={}
    for x in di: ucteh[x['uc_name']]=x['tehsil_name'].title()
    for name,v,st in ucrec: pass
    for u,v in byuc.items():
        st=icm_stats(v); tname=ucteh[u]; teh[tname][0]+=1
        if st['ch'] and st['vac']/st['ch']>=.9: teh[tname][1]+=1
    rows=[[k,v[0],v[1],v[0]-v[1],pct(v[0]-v[1],v[0])] for k,v in sorted(teh.items())]
    tot=[sum(r[i] for r in rows) for i in (1,2,3)]
    rows.append(['District total',tot[0],tot[1],tot[2],pct(tot[2],tot[0])])
    s17=new_slide(prs,hdr,'Share of UCs below 90% ICM recall · Day-1',f'District level · Day-1 · SNID Sep, SNID Nov and NID Dec','PART 2 · ICM',dn)
    tb(s17,457200,1120000,11200000,500000,f'{tot[2]} of {tot[0]} UCs are below the 90% ICM recall benchmark',24,True,RED if tot[2] else GREEN)
    import charts as _c17
    def _ucset(rnd):
        if DAY!='1':
            import glob as _g
            rows_=nov_icm if 'Nov' in rnd else [x for x in load('/tmp/icx/ICM SNID Sep 2026/*.csv') if x['g1_dayofwork'] in DSET]
            by_=collections.defaultdict(list)
            for x in rows_:
                if d=='ALL' or x['district_name']==d: by_[x['uc_name']].append(x)
            v=[icm_stats(z)['vac']/max(1,icm_stats(z)['ch']) for z in by_.values()]
            return len(v),sum(1 for r_ in v if r_<.9)
        v=[x['rc'] for x in DATA['uc'] if x['r']==rnd and (d=='ALL' or x['d']==d) and x.get('rc') is not None]
        return len(v),sum(1 for r_ in v if r_<.9)
    cmpR=[('SNID Sep',)+_ucset('SNID Sep 2026'),('SNID Nov',)+_ucset('SNID Nov 2026'),('NID Dec',len(ucrec),sum(1 for a_ in ucrec if a_[1]<90))]
    cmpR=[c_ for c_ in cmpR if c_[1] and (c_[0]=='NID Dec' or c_[0][-3:].lower() in CSEL)]
    _cats=[c_[0]+(' ' if False else '') for c_ in cmpR]
    _bel=[round(100*c_[2]/c_[1]) for c_ in cmpR]
    _c17.stack100(s17,457200,1700000,6300000,4450000,_cats,[100-b_ for b_ in _bel],_bel,fs=14,gap=55,
        labs=([f'{100-b_}% ({c_[1]-c_[2]} of {c_[1]})' for b_,c_ in zip(_bel,cmpR)],[f'{b_}% ({c_[2]} of {c_[1]})' for b_,c_ in zip(_bel,cmpR)]))
    _rows=[[c_[0],c_[1],c_[1]-c_[2],c_[2],f'{100*c_[2]/c_[1]:.0f}%'] for c_ in cmpR]
    def _cf(i,j,v):
        r_=_rows[i]
        if j==3 and r_[3]>0: return {'color':RED,'bold':True}
        if j==4:
            p_=100*r_[3]/r_[1]
            if p_>=50: return {'fill':'E6A19A','color':'7B1D14','bold':True}
            if p_>0: return {'fill':'F8D7D3','color':RED,'bold':True}
            return {'fill':'D5F0DD','color':GREEN,'bold':True}
        if i==len(_rows)-1: return {'bold':True}
    add_table(s17,['Campaign','UCs monitored','# achieved 90%','# below','% below'],_rows,[1300000,1000000,1000000,800000,800000],top=1800000,rowh=560000,sz=13,cellfn=_cf,left=6900000)
    tb(s17,457200,6260000,11000000,300000,'Green = UCs that achieved the 90% ICM recall benchmark, red = UCs below it. Monitored = UCs with data for Day-1.',11)
    new.append(s17)
    # no ICM cluster
    got={norm(u) for u in byuc}
    missing=[v[0] for k,v in UCLIST[d].items() if k not in got]
    PP=28
    rr=[[u,UCLIST[d][norm(u)][1].title()] for u in sorted(missing)]
    pgs_=[rr[i:i+PP] for i in range(0,len(rr),PP)] or [[]]
    for pi,pg in enumerate(pgs_,1):
        ttl='UCs with no ICM cluster'+(f' ({pi}/{len(pgs_)})' if len(pgs_)>1 else '')+' · Day-1'
        s18=new_slide(prs,hdr,ttl,f'{CAMP} · UCs not assessed by ICM','PART 2 · ICM',dn)
        if not missing: tb(s18,457200,1300000,11000000,600000,'Every UC was assessed by ICM on Day-1.',20,True,GREEN)
        else:
            if pi==1: tb(s18,457200,1100000,11000000,400000,f'{len(missing)} of {len(UCLIST[d])} UCs had no ICM cluster on Day-1',16,True,RED)
            cols=2 if len(pg)>14 else 1
            per=(len(pg)+cols-1)//cols
            for c_ in range(cols):
                part=pg[c_*per:(c_+1)*per]
                if part: add_table(s18,['UC','Tehsil'],part,[2800000,2600000],top=1600000,rowh=290000,sz=11,left=457200+c_*5700000)
        if missing or pi>1: new.append(s18)
        else:
            for sh_ in s17.shapes:
                if sh_.has_text_frame and sh_.text_frame.text.startswith('Green = UCs'): set_tf(sh_.text_frame,sh_.text_frame.text+' Every UC was assessed by ICM on Day-1.')
    # NT / TVBMC by UC
    def uc_tables(n_old,key,title,label):
        old={}
        fld='nt' if key=='team_miss_house' else 'tv'
        for x in DATA['icmn']:
            if x['r']=='SNID Sep 2026' and (d=='ALL' or x['d']==d) and x['y'] in DAYI and x[fld]>0:
                kk=norm(x['u']); t0=old.get(kk,(x['t'].title(),x['u'],0)); old[kk]=(t0[0],t0[1],str(int(int(t0[2])+x[fld])))
        ucs=set(); rows_=[]
        nov_by=collections.defaultdict(float)
        for x in ni: nov_by[x['uc_name']]+=n(x[key])
        dec_by=collections.defaultdict(float)
        for x in di: dec_by[x['uc_name']]+=n(x[key])
        keys=set(nov_by)|set(dec_by)|set(old)
        disp={}
        for u in set(nov_by)|set(dec_by): disp[norm(u)]=(ucname(d,u),ucteh.get(u) or next((y['tehsil_name'].title() for y in ni+di if y['uc_name']==u),''))
        nvn={norm(u):v for u,v in nov_by.items()}; dcn={norm(u):v for u,v in dec_by.items()}
        for k in set(nvn)|set(dcn)|set(old):
            sep=int(old[k][2]) if k in old and old[k][2].strip().isdigit() else 0
            nov=int(nvn.get(k,0)); dec=int(dcn.get(k,0))
            if (sep if 'sep' in CSEL else 0)+(nov if 'nov' in CSEL else 0)+dec==0: continue
            teh_,ucn=(disp[k] if k in disp else (old[k][0],old[k][1]))
            if k in disp: ucn,teh_=disp[k][0],disp[k][1]
            rows_.append([teh_,ucn,sep,nov,dec])
        rows_.sort(key=lambda r:(-r[4],-r[3],r[1]))
        return rows_
    def _cf(i,j,v):
        if j<2: return None
        v=int(v)
        if v==0: return {'color':'9AA5B1'}
        if v>=10: return {'fill':'E6A19A','bold':True}
        if v>=3: return {'fill':'F4C7C1'}
        return {'fill':'FBE6E3'}
    def _body(rows_):
        body=[list(r[:5]) for r in rows_]
        body.append(['Total','',sum(r[2] for r in rows_),sum(r[3] for r in rows_),sum(r[4] for r in rows_)])
        return body
    def _draw(s_,body,label,top,rh_,sz_,left=457200,colw=(2200000,2900000,2000000,2000000,2100000),hh=None):
        def cf2(i,j,v):
            if body[i][0].startswith('Total'): return {'fill':'DCE6EE','color':NAVY,'bold':True}
            if j<2:
                _ci=[2+k for k,cn in enumerate(('sep','nov')) if cn in CSEL]+[4]
                c_=sum(1 for q in [body[i][k] for k in _ci] if int(q)>0)
                if c_==3: return {'fill':'D9665C','color':'FFFFFF','bold':True}
                if c_==2: return {'fill':'F8C9C5','color':'7B1D14','bold':True}
                return None
            if j==4 and int(v)>0: return {'fill':'E6A19A' if int(v)>=3 else 'F4C7C1','color':'7B1D14','bold':True}
            if j>=2: return _cf(i,j,v)
        t=add_table(s_,['Tehsil','UC']+[f'{p} {label}' for p in ['SNID Sep','SNID Nov']]+[f'{CAMP[:-5]} {label}'],body,list(colw),top=top,rowh=rh_,sz=sz_,cellfn=cf2,left=left)
        if hh: t.rows[0].height=Emu(hh)
        return t
    def LEGF(s_):
        from pptx.enum.shapes import MSO_SHAPE
        y=6270000
        tb(s_,457200,y,3900000,300000,'Count shading: light 1–2 · medium 3–9 · dark 10+.',11)
        x=4500000; tb(s_,x,y,1500000,300000,'UC name colour:',11,True)
        x=5650000
        items=[('F8C9C5','Repeated in 2 of the 3 SIAs'),('D9665C','Repeated in all 3 SIAs')] if len(CSEL)==2 else [('F8C9C5','Repeated in both SIAs')]
        for col,txt in items:
            sw=s_.shapes.add_shape(MSO_SHAPE.RECTANGLE,Emu(x),Emu(y+50000),Emu(260000),Emu(190000)); sw.fill.solid(); sw.fill.fore_color.rgb=RGBColor.from_string(col); sw.line.color.rgb=RGBColor.from_string('9AA5B1'); sw.line.width=Pt(0.5)
            tb(s_,x+320000,y,2100000,300000,txt,11); x+=2450000
    def _head(rows_,label):
        nd=sum(1 for r in rows_ if r[4]>0); tdc=sum(r[4] for r in rows_)
        return (f'{nd} UCs reported {label} in {CAMP[:-5]}: {tdc:,} children in total',RED) if nd else (f'No {label} reported in {CAMP[:-5]}',GREEN)
    def render_uc(rows_,title,label):
        pages=[]; chunk=29
        for pi in range(0,max(1,len(rows_)),chunk):
            part=rows_[pi:pi+chunk]
            s_=new_slide(prs,hdr,title+(' (continued)' if pi else ''),f'{label} by UC · most recent 3 SIAs · highest in {CAMP} first','PART 2 · ICM',dn)
            if part:
                if pi==0: t_,c_=_head(rows_,label); tb(s_,457200,1110000,11200000,420000,t_,17,True,c_)
                else: tb(s_,457200,1110000,11200000,420000,f'{label} by UC (continued)',17,True,NAVY)
                last=pi+chunk>=len(rows_)
                body=[list(r[:5]) for r in part]
                if last: body.append(['Total (all UCs)','',sum(r[2] for r in rows_),sum(r[3] for r in rows_),sum(r[4] for r in rows_)])
                h=(len(body)+1)//2; L=body[:h]; R=body[h:]
                rh_=min(420000,int((6150000-1600000-470000)/h)); sz_=14 if rh_>=380000 else 13 if rh_>=330000 else 12 if rh_>=290000 else 11
                cw=(1250000,1550000,930000,930000,903800)
                _draw(s_,L,label,1580000,rh_,sz_,457200,cw,470000)
                if R: _draw(s_,R,label,1580000,rh_,sz_,457200+sum(cw)+150000,cw,470000)
            else: tb(s_,457200,1300000,11000000,500000,f'No {label} reported in the last 3 SIAs.',18,True,GREEN)
            LEGF(s_)
            pages.append(s_)
        return pages
    nt_rows=uc_tables(19,'team_miss_house','UC-wise NTs reported · Day-1','NTs')
    tv_rows=uc_tables(20,'team_miss_child','UC-wise TVBMCs reported · Day-1','TVBMCs')
    if False:
        s_=new_slide(prs,hdr,'UC-wise NTs and TVBMCs reported · Day-1',f'NTs and TVBMCs by UC · most recent 3 SIAs · highest in {CAMP} first','PART 2 · ICM',dn)
        y=1110000
        avail=6150000-1110000-2*420000
        rh_=min(430000,int(avail/(len(nt_rows)+len(tv_rows)+4)))
        sz_=14 if rh_>=380000 else 12
        for rws,lab in ((nt_rows,'NTs'),(tv_rows,'TVBMCs')):
            t_,c_=_head(rws,lab); tb(s_,457200,y,11200000,380000,t_,15,True,c_)
            body=_body(rws); _draw(s_,body,lab,y+400000,rh_,sz_); y+=400000+rh_*(len(body)+1)+110000
        LEGF(s_)
        new.append(s_)
    else:
        new+=render_uc(nt_rows,'UC-wise NTs reported · Day-1','NTs')
        new+=render_uc(tv_rows,'UC-wise TVBMCs reported · Day-1','TVBMCs')
    # cadre
    def grp(x):
        t=x['designation_title']
        if t=='District Polio Officer': return 0
        if t=='District NSTOP Officer': return 1
        if t in ('UCPO','UCSP','TTSP/TUSP','DCF','CCO','Independent Monitor'): return 2
        if t in ('UCMO','Area Incharge (AIC)','Other (Specify)','AIC'): return 3
        return 4
    names=['DPO (District Polio Officer)','NSTOP','UC level partner staff (UCPO, UCSP, TTSP, DCF, CCO, independent monitors)','UC level health staff (UCMOs, AICs, others)','Other cadres (TPO/TDO, DHO/CEO, provincial and others)']
    g=collections.defaultdict(list)
    for x in di: g[grp(x)].append(x)
    # missed/poorly covered areas: not in raw ICM rows -> omit
    rows=[]
    for k in range(5):
        v=g.get(k,[])
        if not v: continue
        st=icm_stats(v); rows.append([names[k],st['cl'],fmt(st['ch']),pct(st['vac'],st['ch'],1),fmt(st['nt']),fmt(st['tv']),fmt(st['ffm'])])
    def _cadre_cf(i,j,v):
        try: x=float(str(v).replace(',','').replace('%',''))
        except: return None
        if j==3: return {'fill':'D5F0DD' if x>=90 else 'F8D7D3','color':GREEN if x>=90 else RED,'bold':True}
        if j in (4,5,6): return {'fill':'F8D7D3','color':RED,'bold':True} if x>0 else {'fill':'D5F0DD','color':GREEN,'bold':True}
    s21=new_slide(prs,hdr,'Issues identified by cadre · Day-1',f'{CAMP} · what each monitoring cadre found','PART 2 · ICM',dn)
    add_table(s21,['Cadre','Clusters monitored','Children seen','Recall %','# of HH missed by team (NT)','TVBMC children','FFM'],rows,[4300000,1200000,1200000,1100000,1450000,1200000,797120],top=1188720,rowh=520000,sz=14,cellfn=_cadre_cf)
    tb(s21,457200,6000000,11000000,300000,'Recall: green 90% or more, red below. NT, TVBMC and FFM: green = none reported, red = reported. Missed and poorly covered area counts are not part of the ICM cluster file.',11)
    new.append(s21)

    # ---- ICM clusters with no missed children (2 slides) ----
    def _nmok(v):
        ch=sum(n(x['child_0_59']) for x in v);va=sum(n(x['child_0_59_vac']) for x in v);se=sum(n(x['total_seen']) for x in v);fm=sum(n(x['total_finger_mark']) for x in v)
        return ch-va==0 and se==fm,ch,va,se,fm
    def _heat(p):
        t=min(1.0,p/50.0); a=(253,232,230); b=(229,115,107); c=''.join('%02X'%round(a[i]+(b[i]-a[i])*t) for i in range(3)); return {'fill':c,'color':'1F2A37','bold':True}
    _cl=collections.defaultdict(list)
    for x in di: _cl[x['unique_id']].append(x)
    _cd=[]  # per cluster: designation, surveyor, uc, ok,ch,va,se,fm
    for u_,v_ in _cl.items():
        ok_,ch_,va_,se_,fm_=_nmok(v_); h_=v_[0]
        _cd.append(dict(dg=h_['designation_title'].strip(),sv=h_['col_surveyor_name'].strip(),uc=ucname(d,h_['uc_name']),ok=ok_,ch=ch_,va=va_,se=se_,fm=fm_))
    NM=[]
    if _cd:
        T=len(_cd); K=sum(1 for c_ in _cd if c_['ok']); U_=[c_ for c_ in _cd if c_['dg']=='UCMO']; O_=[c_ for c_ in _cd if c_['dg']!='UCMO']
        row=lambda lab,L:[lab,len(L),sum(1 for c_ in L if c_['ok']),f"{100*sum(1 for c_ in L if c_['ok'])/len(L):.0f}%" if L else '–']
        sA=new_slide(prs,hdr,'ICM clusters with no missed children · Day-1',f'{CAMP} · Day-1 ICM data · no missed child = all children checked were vaccinated and all seen had a finger mark','PART 2 · ICM',dn)
        rA=[row(dn+' – all',_cd),row('UCMO',U_),row('All other cadres',O_)]
        def cfA(i,j,v):
            if j==3 and v!='–': return _heat(float(v.rstrip('%')))
            if j==0: return {'bold':True}
        add_table(sA,['Group','Clusters monitored','No missed children','% of clusters'],rA,[3600000,2500000,2600000,2547120],top=1150000,rowh=430000,sz=16,cellfn=cfA)
        tb(sA,457200,3050000,11200000,330000,'By cadre (darker red = higher % of clusters with no missed children)',15,True,NAVY)
        cg=collections.OrderedDict()
        for c_ in sorted(_cd,key=lambda c_:c_['dg']): cg.setdefault(c_['dg'],[]).append(c_)
        cr_=sorted(cg.items(),key=lambda kv:(-len(kv[1]),kv[0]))
        top=cr_[:6]; rest=cr_[6:]
        rB=[row(k,v) for k,v in top]
        if rest: rB.append(row(f'Remaining cadres ({len(rest)} others)',[c_ for k,v in rest for c_ in v]))
        def cfB(i,j,v):
            if j==3 and v!='–': return _heat(float(v.rstrip('%')))
            if j==0: return {'bold':True}
        add_table(sB:=sA,['Cadre','Clusters','No missed children','% of clusters'],rB,[3600000,2500000,2600000,2547120],top=3400000,rowh=330000,sz=13,cellfn=cfB)
        tb(sA,457200,6260000,11000000,300000,'Day-1 clusters only. UCMO = union council medical officer.',11)
        NM.append(sA)
        sv=collections.OrderedDict()
        for c_ in _cd: sv.setdefault((c_['uc'],c_['sv'],c_['dg']),[]).append(c_)
        R=[]
        for (uc_,sv_,dg_),L in sv.items():
            k_=sum(1 for c_ in L if c_['ok'])
            if k_>0: R.append([uc_.upper(),(sv_.title() if sv_.islower() or sv_.isupper() else sv_),dg_[:22],len(L),k_,f'{100*k_/len(L):.0f}%',f"{sum(c_['ch'] for c_ in L):,.0f}",f"{sum(c_['va'] for c_ in L):,.0f}",f"{sum(c_['se'] for c_ in L):,.0f}",f"{sum(c_['fm'] for c_ in L):,.0f}"])
        R.sort(key=lambda r:(-r[4],-float(r[5].rstrip('%')),r[0],r[1]))
        PG=15; pgs=[R[i:i+PG] for i in range(0,len(R),PG)] or [[]]
        for pi,pg in enumerate(pgs,1):
            sS=new_slide(prs,hdr,'Surveyors with no missed children · Day-1'+(f' ({pi}/{len(pgs)})' if len(pgs)>1 else ''),'UC and surveyor wise · darker red = higher % of clusters with no missed children','PART 2 · ICM',dn)
            if not pg: tb(sS,457200,1300000,11000000,500000,'No cluster without missed children was found on Day-1.',18,True,GREEN)
            else:
                def cfS(i,j,v):
                    if j==5: return _heat(float(v.rstrip('%')))
                    if j==0: return {'bold':True}
                add_table(sS,['UC','Surveyor','Designation','Clusters conducted','No missed children','% no missed','Checked on recall','Vaccinated on recall','Total seen','With FM'],pg,[1950000,1900000,1900000,820000,820000,760000,820000,860000,760000,657120],top=1130000,rowh=330000,sz=12,cellfn=cfS)
            NM.append(sS)
    NMX[d]=NM
    # ---- Part 3 AIC ----
    ai=D(dec_aic,d); AIC_IND=[('Vaccine carrier',lambda x:x['is_vacc_carrier']=='1'),('OPV vials',lambda x:x['is_opv_vials']=='1'),('Cold chain maintained',lambda x:x['is_coldchain_within_vacc_cntr']=='1'),
      ('Finger markers',lambda x:x['is_finger_marker']=='1'),('Supervisor supported teams',lambda x:x['g1_sup_suprvsn']=='1'),('Name and ID match',lambda x:x['g_name_match']=='1'),
      ('Microplan updated',lambda x:x['is_microplan_u_copy']=='1'),('Checklist completed',lambda x:x['g1_Comp_tm_hhform']=='1'),('Quality of the IPC skills of the supervisor',lambda x:n(x['g_ipc_team'])>=1)]
    tm=D(dec_team,d)
    TEAM_IND=[('Female','g1_team_composition_female'),('Adult','g1_team_composition_adult'),('Name Matches ID','g1_NamesMP_match'),('Quality of Markers','g1_quality_marker'),('Training','g1_T_memTrained'),
      ('Cold Chain- approved Vaccine carrier','cc:NEOC approved'),('Cold Chain- lid and seal properly','cc:Lid and seal'),('Cold Chain- no water inside carrier','cc:No water'),
      ('Dry','g1_opv_dry_dry'),('Valid VVM','g1_opv_dry_valid_vvm'),('Intact Label','g1_opv_dry_intact'),('Vial Properly Recapped','g1_opv_dry_re_capped'),('Vacc. Children matched with doses','g1_matched_admin_team'),
      ('Tally Sheet filling','g1_t_sheet_accurate'),('Team administered Vitamin-A','g1_vitamin_a'),('Record of Missed Children','g1_T_recordedMissed'),('Location in Route Map','g1_T_mapAvailable'),('Proper Workload','g1_Tworkload'),
      ('Asking Newborn, NA, SC','g2_T_chiledAwayHome'),('Asking for AFP & RI','g2_T_rmAFP'),('Marker Used for FM Only','g2_T_markerUsed'),('Marking FM fully','g2_T_CfMarked'),('Minimizing Vaccine Wastage','g2_T_childVaccinatedToday')]
    TEAM_DISP={'Adult':'Teams above 18 years','Name Matches ID':'Names matching with MP','Training':'Trained teams','Cold Chain- no water inside carrier':'Teams having no water inside the vaccine carrier','Asking for AFP & RI':'Teams asking for AFP and EI zero dose'}
    ISS_DISP={'Asking Newborn, NA, SC':'Teams not asking about newborn, NA and sleeping children','Asking for AFP & RI':'Teams not asking for AFP and EI zero dose','Marker Used for FM Only':'Teams not using the finger marker for finger marking only','Marking FM fully':'Teams not finger-marking children fully','Record of Missed Children':'Teams not recording missed children','Tally Sheet filling':'Teams not filling the tally sheet accurately','Team administered Vitamin-A':'Teams not administering Vitamin-A','Minimizing Vaccine Wastage':'Teams not minimizing vaccine wastage','Vacc. Children matched with doses':'Teams whose vaccinated children do not match the doses'}
    def tm_pct(rows_,c):
        if c.startswith('cc:'):
            a_=[x for x in rows_ if x.get('cold_chain','')!='']; return 100*sum(1 for x in a_ if c[3:] in x['cold_chain'])/max(1,len(a_))
        return 100*sum(1 for x in rows_ if x[c]=='1')/max(1,sum(1 for x in rows_ if x[c] in('0','1')))
    def rank_slide(sli,vals_names,nrows,label,unit,bm=None,note=''):
        bm=bm or (lambda nm:100.0)
        # vals_names: list (name,pct) ; charts: [weak, strong]
        vs=sorted(vals_names,key=lambda a:a[1]); ch=[sh for sh in sli.shapes if sh.has_chart]
        kw=len(list(ch[0].chart.plots[0].categories)); weak=vs[:kw]; strong=vs[kw:]
        recolor_chart(ch[0].chart,[a[0] for a in weak],[round(a[1],1) for a in weak],[bm(a[0]) for a in weak])
        recolor_chart(ch[1].chart,[a[0] for a in strong[::-1]][:len(strong)],[round(a[1],1) for a in strong[::-1]],[bm(a[0]) for a in strong[::-1]])
        replace_all(sli,[('tehsil total','district total')])
        if note: replace_all(sli,[('green meets the benchmark, red does not',note)])
        meet=sum(1 for a in vs if round(a[1],1)>=bm(a[0]))
        txt=[sh for sh in sli.shapes if sh.has_text_frame]
        for k,sh in enumerate(txt):
            t=sh.text_frame.text
            if t.strip()==label and k>0: set_tf(txt[k-1].text_frame,str(nrows))
            if t.startswith('indicators meet') and k>0: set_tf(txt[k-1].text_frame,f'{meet} of {len(vs)}')
            if t.startswith('weakest:') and k>0: set_tf(txt[k-1].text_frame,f'{vs[0][1]:.1f}%'); set_tf(sh.text_frame,f'weakest: {vs[0][0]}')
    if ai:
        rank_slide(sl[24],[(nm,100*sum(1 for x in ai if f(x))/len(ai)) for nm,f in AIC_IND],len(ai),'AICs monitored','AIC',note='green meets the 100% benchmark, red is below 100%')
    else: pass
    if tm:
        rank_slide(sl[29],[(TEAM_DISP.get(nm,nm),tm_pct(tm,c)) for nm,c in TEAM_IND],len(tm),'Teams monitored','team',bm=lambda nm:80.0 if nm=='Female' else 100.0,note='green meets the benchmark (100%; Female 80%), red does not')
    # issues
    def issue_slides(secs,title,hdrcols,pageprefix):
        # secs: list of (name,count_label,rows)
        pages=[];cur=[];used=0;cap=19
        out=[]
        for name,unit,rws in secs:
            if not rws: continue
            i=0; first=True
            while i<len(rws):
                ov=2 if not cur else 1
                room=cap-used-ov
                if room<2:
                    out.append(cur);cur=[];used=0;ov=2;room=cap-2
                take=rws[i:i+room]
                cur.append((name+('' if first else ' (continued)'),(f'{len(rws)} {unit}' if len(rws)!=1 else f'1 {unit[:-1]}'),take)); used+=ov+len(take); i+=len(take); first=False
        if cur: out.append(cur)
        slides=[]
        for k,page in enumerate(out):
            s_=new_slide(prs,hdr,title+('' if k==0 else f' ({k+1})'),f'{CAMP} · Day-1 only','PART 3 · PROCESS INDICATORS',dn)
            rowsx=[];meta=[]
            for gi_,(name,cnt,rws) in enumerate(page):
                rowsx.append([name]+['']*(len(hdrcols)-2)+[cnt]); meta.append('sec')
                if gi_==0: rowsx.append(hdrcols); meta.append('hdr')
                for r_ in rws: rowsx.append(r_); meta.append('d')
            ncol=len(hdrcols); w=11247120; cw=[2700000]+[ (w-2700000)//(ncol-1)]*(ncol-1)
            def cf(i,j,v):
                m=meta[i]
                if m=='sec': return {'fill':TEAL,'color':'FFFFFF','bold':True}
                if m=='hdr': return {'fill':'DCE6EE','color':NAVY,'bold':True}
            # header row of table unused -> use first row as 'header' with dummy: we pass header=hdrcols but hide
            t=add_table(s_,hdrcols,rowsx,cw,top=1130000,rowh=265000,sz=11,cellfn=cf)
            tbl=t._tbl; tbl.remove(tbl.tr_lst[0])  # drop dummy header row
            for ri,m in enumerate(meta):
                if m=='sec':
                    c0=t.cell(ri,0); txt=rowsx[ri][0]+'  ·  '+rowsx[ri][-1]
                    c0.merge(t.cell(ri,ncol-1))
                    tf=c0.text_frame
                    for p_ in list(tf.paragraphs)[1:]: p_._p.getparent().remove(p_._p)
                    p0=tf.paragraphs[0]
                    for r_ in list(p0.runs)[1:]: r_._r.getparent().remove(r_._r)
                    p0.runs[0].text=txt; p0.alignment=PP_ALIGN.CENTER
            slides.append(s_)
        if not slides:
            s_=new_slide(prs,hdr,title,f'{CAMP} · Day-1 only','PART 3 · PROCESS INDICATORS',dn); tb(s_,457200,1300000,11000000,500000,'No issues recorded on Day-1.',20,True,GREEN); slides.append(s_)
        return slides
    def ucrow(x,last): return [ucname(d,x['uc_name']),x['surveyor_name'].strip(),x['designation_title'] if 'designation_title' in x else x['designation'],last]
    aic_secs=[('AICs not filling the supervisory form',lambda x:x['g1_Comp_tm_hhform']=='0'),('AICs without finger markers',lambda x:x['is_finger_marker']=='0'),('AICs without micro plan copy',lambda x:x['is_microplan_u_copy']=='0'),
      ('AICs without vaccine carrier',lambda x:x['is_vacc_carrier']=='0'),('AICs without OPV vials',lambda x:x['is_opv_vials']=='0'),('AICs without cold chain maintained',lambda x:x['is_coldchain_within_vacc_cntr']=='0'),('AICs with poor IPC skills',lambda x:n(x['g_ipc_team'])==0)]
    secs=[(nm,'AICs',[ucrow(x,x['g1_supv_name'].strip()) for x in ai if f(x)]) for nm,f in aic_secs]
    aic_sl=issue_slides(secs,'AIC Monitoring – Major Issues',['UC','Monitor','Designation','AIC Name'],'')
    team_secs=[('Asking Newborn, NA, SC','g2_T_chiledAwayHome'),('Asking for AFP & RI','g2_T_rmAFP'),('Marker Used for FM Only','g2_T_markerUsed'),('Marking FM fully','g2_T_CfMarked'),
      ('Record of Missed Children','g1_T_recordedMissed'),('Tally Sheet filling','g1_t_sheet_accurate'),('Team administered Vitamin-A','g1_vitamin_a'),('Minimizing Vaccine Wastage','g2_T_childVaccinatedToday'),('Vacc. Children matched with doses','g1_matched_admin_team')]
    secs=[]
    for nm,c in team_secs:
        rws=[[ucname(d,x['uc_name']),x['surveyor_name'].strip(),x['designation'] if False else x['designation_title'],x['g1_aic_name'].strip(),x['g1_team_no']] for x in tm if (c.startswith('cc:') and x.get('cold_chain','')!='' and c[3:] not in x['cold_chain']) or (not c.startswith('cc:') and x[c]=='0')]
        secs.append((ISS_DISP.get(nm,nm),'teams',rws))
    team_sl=issue_slides(secs,'Mobile Team Monitoring – Major Issues',['UC','Monitor','Designation','AIC Name','Team#'],'')
    # ---- key points slide ----
    kp=sl[35]
    body=shape_by_text(kp,r'^Day-1 coverage|Day-1 coverage')
    lines=[f'• ICM recall {pct(S["vac"],S["ch"],1)} ({fmt(S["vac"])} of {fmt(S["ch"])} children) in {S["cl"]} clusters; {len([a for a in ucrec if a[1]<90])} of {len(ucrec)} UCs below 90%.',
           f'• Missed children: NT {fmt(S["nt"])}, TVBMC {fmt(S["tv"])}, away {fmt(S["na"])}, refusals {fmt(S["ref"])}.']
    if ai:
        w=sorted([(100*sum(1 for x in ai if f(x))/len(ai),nm) for nm,f in AIC_IND])[0]; lines.append(f'• AIC monitoring: {len(ai)} AICs monitored; weakest indicator {w[1]} ({w[0]:.1f}%).')
    if tm:
        w=sorted([(tm_pct(tm,c),TEAM_DISP.get(nm,nm)) for nm,c in TEAM_IND])[0]; lines.append(f'• Team monitoring: {len(tm)} teams monitored; weakest indicator {w[1]} ({w[0]:.1f}%).')
    import cov as _c0; _S0=_c0.dec_summary(d,DATA)
    if _S0: lines.append(f"• Part 1 coverage: {_S0['pct']:.1f}% total HH coverage in {_S0['n']} of {_S0['ntot']} UCs reported so far; same-day missed coverage {_S0['sdpct']:.1f}%; {_S0['still']:,.0f} children still missed (NA {_S0['sna']:,.0f}, refusals {_S0['sref']:,.0f}).")
    else: lines.append(f'• Part 1 coverage: NID Dec Day-1 coverage data not yet uploaded.')
    if body:
        tf=body.text_frame; set_tf(tf,'\n'.join(lines) if False else lines[0])
        # add extra paragraphs copying first
        p0=tf.paragraphs[0]
        for ln in lines[1:]:
            newp=copy.deepcopy(p0._p); p0._p.getparent().append(newp)
            from pptx.text.text import _Paragraph
            _Paragraph(newp,p0._parent).runs[0].text=ln
    # ---- coverage slides 3,4: shift & fill Dec ----
    import cov as _c; DSUM=_c.dec_summary(d,DATA)
    SSEP=_c.dec_summary(d,DATA,'SNID Sep 2026') if DAY!='1' else None; SNOV=_c.dec_summary(d,DATA,'SNID Nov 2026') if DAY!='1' else None
    f0=lambda x:f'{x:,.0f}'
    DMAP=lambda S:{'Daily Target (HH)':f0(S['tg']),'Coverage (HH)':f0(S['hh']),'Same day coverage – missed children':f0(S['sd']),'Total coverage (HH)':f0(S['tot']),'% Total HH coverage':f"{S['pct']:.1f}%",'MMP covered':f0(S['mmp']),'Guests covered':f0(S['guests']),'Vaccinated at school':f0(S['school']),'Vaccinated in streets':f0(S['streets']),'Vaccinated at transit points':f0(S['transit']),'Vaccinated at fixed centres':f0(S['fixed']),'Recorded NA':f0(S['recna']),'Recorded refusals':f0(S['recref']),'Total recorded missed':f0(S['rec']),'Covered NA':f0(S['covna']),'Covered refusals':f0(S['covref']),'Total covered missed':f0(S['sd']),'% Same-day missed coverage':f"{S['sdpct']:.1f}%",'Still NA':f0(S['sna']),'Still refusals':f0(S['sref']),'Total still missed':f0(S['still']),'% Still missed against recorded':f"{S['stillrec']:.1f}%",'% Still missed against HH target':f"{S['stilltg']:.2f}%",'Zero dose children':f0(S['zero']),'AFP cases reported':f0(S['afp'])}
    for idx in (2,3):
        for sh in sl[idx].shapes:
            if sh.has_table:
                t=sh.table
                for j,h in enumerate(['SNID Sep','SNID Nov','NID Dec']): cell_set(t.cell(0,2+j),h)
                for r in list(t.rows)[1:]:
                    cell_set(r.cells[2],r.cells[3].text); cell_set(r.cells[3],r.cells[4].text); cell_set(r.cells[4],'',fill='F3F6F9',color='5F6B7A')
                    lab=r.cells[1].text; v=DSUM and DMAP(DSUM).get(lab)
                    if v is not None:
                        import copy as _cp
                        c3=r.cells[3]; c4=r.cells[4]
                        old=c4._tc.tcPr; ntc=_cp.deepcopy(c3._tc.tcPr)
                        if old is not None: c4._tc.remove(old)
                        c4._tc.append(ntc)
                        rrun=c3.text_frame.paragraphs[0].runs; bd=bool(rrun and rrun[0].font.bold)
                        cell_set(c4,v,color='1F2A37',bold=bd)
                    if DAY!='1':
                        for cc_,S_ in ((2,SSEP),(3,SNOV)):
                            vv_=S_ and DMAP(S_).get(lab)
                            if vv_ is not None: cell_set(r.cells[cc_],vv_)
                    rule={'% Total HH coverage':lambda x:x>=95,'% Same-day missed coverage':lambda x:x>=40,'% Still missed against recorded':lambda x:x<=5,'% Still missed against HH target':lambda x:x<=0.75}.get(lab)
                    if rule:
                        for cc in (2,3,4):
                            tx=r.cells[cc].text.replace('%','').replace(',','').strip()
                            try: val=float(tx)
                            except: continue
                            okc=rule(val); cell_set(r.cells[cc],r.cells[cc].text,fill='D5F0DD' if okc else 'F8D7D3',color=GREEN if okc else RED,bold=True)
        if idx==3 and DAY=='1234': redesign34(sl,d,DATA,f0)
        if idx==3 and DAY=='123':
            import copy as _cp2
            _t=[sh for sh in sl[idx].shapes if sh.has_table][0].table
            _rows=list(_t.rows); _zi=[i for i,r_ in enumerate(_rows) if r_.cells[1].text.strip()=='Zero dose children']
            if _zi:
                _zr=_rows[_zi[0]]._tr; _last=_rows[-1]._tr
                _oc=_zr.tc_lst[0]
                def _lo(rn):
                    U=[u for u in DATA['uc'] if u['r']==rn and (d=='ALL' or u['d']==d)]
                    return [sum((u.get('lor') or 0) for u in U),sum((u.get('loc') or 0) for u in U),sum((u.get('lo') or 0) for u in U)]
                _vals=[_lo('SNID Sep 2026'),_lo('SNID Nov 2026'),_lo('NID Dec 2026')]
                _prev=_last
                for _k,_lab in enumerate(['Leftover areas: children recorded','Leftover areas: children covered','Still leftover (not yet covered)']):
                    _nr=_cp2.deepcopy(_zr); _c0=_nr.tc_lst[0]
                    if _c0.get('rowSpan'): del _c0.attrib['rowSpan']
                    _c0.set('vMerge','1')
                    _prev.addnext(_nr); _prev=_nr
                    from pptx.table import _Row
                    _row=_Row(_nr,_t)
                    cell_set(_row.cells[0],''); cell_set(_row.cells[1],_lab,bold=(_k==2))
                    for _j in range(3): cell_set(_row.cells[2+_j],f0(_vals[_j][_k]),bold=(_k==2))
                _oc.set('rowSpan','5')
        msg=(f'NID Dec Day-1 (control room, before catch-up): {DSUM["n"]} of {DSUM["ntot"]} UCs of this district have reported so far; figures cover those UCs only.' if DSUM else 'NID Dec Day-1 coverage: no UC of this district has reported to the control room yet. Column left blank.')
        tsh=[sh for sh in sl[idx].shapes if sh.has_table][0]; nrr=len(tsh.table.rows)
        rh_=min(int(tsh.table.rows[0].height),int((5400000-tsh.top)/nrr))
        for r_ in tsh.table.rows: r_.height=Emu(rh_)
        fn_=[sh for sh in sl[idx].shapes if sh.has_text_frame and sh.text_frame.text.strip().startswith(('MMP coverage','Daily still'))]
        if fn_:
            fn_=fn_[0]; fn_.top=Emu(tsh.top+nrr*rh_+130000)
            for sh_ in [x for x in sl[idx].shapes if x.has_text_frame and x.text_frame.text.strip().startswith('Day-1 partial data available')]:
                msg=msg+' · '+sh_.text_frame.text.strip().replace('Day-1 partial data available: ','Sep/Nov: '); sh_._element.getparent().remove(sh_._element)
            p_=fn_.text_frame.add_paragraph(); r_=p_.add_run(); r_.text=msg; r_.font.size=Pt(11); r_.font.bold=True; r_.font.name='Calibri'; r_.font.color.rgb=RGBColor.from_string(RED)
        else: tb(sl[idx],457200,tsh.top+nrr*rh_+40000,11000000,300000,msg,11,True,RED)
    # Part titles
    for idx in (1,):
        pass
    # ---- order ----
    keep=[sl[0],sl[1],sl[2],sl[3],sl[12],sl[13],sl[14],sl[15]]+new[:1]+new[1:2]+new[2:]  # placeholder, rearranged below
    nt=len(uc_tables.__code__.co_varnames)  # unused
    return prs,sl,new,aic_sl,team_sl,sl0

def redesign34(sl,d,DATA,f0):
    """4 Days Cumulative: slide 3/4 layout with leftover shown separately (leftover is folded into the cumulative totals)"""
    import copy as _cp
    from pptx.table import _Row
    t3=[sh for sh in sl[2].shapes if sh.has_table][0].table; t4=[sh for sh in sl[3].shapes if sh.has_table][0].table
    def rowmap(t): return {r.cells[1].text.strip():r for r in t.rows}
    R3=rowmap(t3); R4=rowmap(t4)
    def num(c):
        try: return int(c.text.replace(',','').strip())
        except Exception: return None
    def lo(rn):
        U=[u for u in DATA['uc'] if u['r']==rn and (d=='ALL' or u['d']==d)]
        return [sum((u.get('lor') or 0) for u in U),sum((u.get('loc') or 0) for u in U),sum((u.get('lo') or 0) for u in U)]
    V=[lo('SNID Sep 2026'),lo('SNID Nov 2026'),lo('NID Dec 2026')]
    def clone_after(src,anchor,label,vals,bold=None):
        n=_cp.deepcopy(src._tr); anchor._tr.addnext(n); r=_Row(n,t4 if src in list(t4.rows) else t3)
        cell_set(r.cells[1],label,bold=bold)
        for j in range(3): cell_set(r.cells[2+j],f0(vals[j]) if vals[j] is not None else '',bold=bold)
        return r
    def sub(row,col_vals):
        for j in range(3):
            c=row.cells[2+j]; n=num(c)
            if n is not None and col_vals[j] is not None: cell_set(c,f0(n-col_vals[j]))
    # slide 4
    rn,rf,rt=R4['Recorded NA'],R4['Recorded refusals'],R4['Total recorded missed']
    cn,cf,ct=R4['Covered NA'],R4['Covered refusals'],R4['Total covered missed']
    sn,sf,st=R4['Still NA'],R4['Still refusals'],R4['Total still missed']
    sub(rn,[v[0] for v in V]); sub(cn,[v[1] for v in V]); sub(sn,[v[2] for v in V])
    stot=[num(st.cells[2+j]) for j in range(3)]
    sd=R4['% Same-day missed coverage']
    clone_after(rf,rf,'Recorded Left over',[v[0] for v in V])
    clone_after(cf,cf,'Leftover Covered',[v[1] for v in V])
    clone_after(sf,sf,'Still Leftover',[v[2] for v in V])
    inc=clone_after(st,st,'Still Missed Including Leftover',stot,bold=True)
    cell_set(st.cells[1],'Still missed without leftover',bold=True)
    for j in range(3):
        if stot[j] is not None: cell_set(st.cells[2+j],f0(stot[j]-V[j][2]),bold=True)
    # move same-day %, zero dose, AFP to slide 3
    zd,afp=R4['Zero dose children'],R4['AFP cases reported']
    pt=R3['% Total HH coverage']
    n=_cp.deepcopy(sd._tr); pt._tr.addnext(n); r=_Row(n,t3); cell_set(r.cells[1],'Same Day Missed Children Coverage %',bold=True)
    for j,rn_ in enumerate(('SNID Sep 2026','SNID Nov 2026','NID Dec 2026')):
        U=[u for u in DATA['uc'] if u['r']==rn_ and (d=='ALL' or u['d']==d) and u.get('sdc') is not None and u.get('rm') is not None]
        rm_=sum(u['rm'] for u in U); sd_=sum(u['sdc'] for u in U)
        if rm_:
            v_=100*sd_/rm_; ok_=v_>=40
            cell_set(r.cells[2+j],f'{v_:.1f}%',fill='D5F0DD' if ok_ else 'F8D7D3',color=GREEN if ok_ else RED,bold=True)
        else: cell_set(r.cells[2+j],'',bold=True)
    last3=list(t3.rows)[-1]
    z=_cp.deepcopy(zd._tr); last3._tr.addnext(z); zr=_Row(z,t3)
    c0=z.tc_lst[0]
    if c0.get('rowSpan'): del c0.attrib['rowSpan']
    c0.set('vMerge','1'); cell_set(zr.cells[0],'')
    a=_cp.deepcopy(afp._tr); z.addnext(a)
    for tr in (sd._tr,zd._tr,afp._tr): tr.getparent().remove(tr)
    # group label spans
    def span(t,label,n_):
        for r_ in t.rows:
            if r_.cells[0].text.strip()==label and r_._tr.tc_lst[0].get('rowSpan'): r_._tr.tc_lst[0].set('rowSpan',str(n_))
    span(t4,'Recorded missed',4); span(t4,'Covered missed',4); span(t4,'Still missed',7)
    span(t3,'HH Coverage',6); span(t3,'Other Coverages',8)

def fit_leftover(prs):
    """Slide with leftover rows: keep table compact and the footnote below it."""
    for s_ in prs.slides:
        for sh in s_.shapes:
            if getattr(sh,'has_table',False) and sh.has_table and any(c.text.startswith(('Leftover areas','Still Missed Including','Same Day Missed Children Coverage')) for r in sh.table.rows for c in r.cells):
                t=sh.table; nr=len(t.rows); rh=int((5200000-sh.top)/nr)
                for r in t.rows:
                    r.height=Emu(rh)
                    for c in r.cells:
                        c.margin_top=Emu(15000); c.margin_bottom=Emu(15000)
                        for p in c.text_frame.paragraphs:
                            for rn in p.runs: rn.font.size=Pt(12 if any(c.text.startswith('Same Day Missed Children Coverage') for r_ in t.rows for c in r_.cells) else 11)
                y=sh.top+nr*rh+60000
                for x in s_.shapes:
                    if x.has_text_frame and x is not sh and x.top>=sh.top+nr*rh-400000 and x.top<6300000 and x.text_frame.text.strip().startswith(('Daily still','MMP coverage','Same-day')):
                        x.top=Emu(y); x.text_frame.paragraphs[0].runs[0].font.size=Pt(10) if x.text_frame.paragraphs[0].runs else None
                        y+=0
                        if DAY=='1234' and any(c.text.startswith('Still Missed Including') for r_ in t.rows for c in r_.cells):
                            import copy as _cpf
                            p0=x.text_frame.paragraphs[0]; np_=_cpf.deepcopy(p0._p); x.text_frame._txBody.append(np_)
                            from pptx.text.text import _Paragraph
                            q=_Paragraph(np_,p0._parent)
                            for r_ in q.runs[1:]: r_._r.getparent().remove(r_._r)
                            q.runs[0].text='Final cumulative: covered missed includes catch-up, after-catch-up and leftover-area coverage; recorded missed includes leftover-area children (Dec after-catch-up not yet uploaded).'
                        if DAY=='1234' and any(c.text.startswith('Same Day Missed Children Coverage') for r_ in t.rows for c in r_.cells) and 'MMP' in x.text_frame.text:
                            import copy as _cpf
                            p0=x.text_frame.paragraphs[0]; np_=_cpf.deepcopy(p0._p); x.text_frame._txBody.append(np_)
                            from pptx.text.text import _Paragraph
                            q=_Paragraph(np_,p0._parent)
                            for r_ in q.runs[1:]: r_._r.getparent().remove(r_._r)
                            q.runs[0].text='Same Day Missed Children Coverage % = missed children covered the same day (control room, before catch-up) ÷ recorded missed children; same method as the dashboard.'
                            if False: pass
                        for sh2 in s_.shapes:
                            if sh2.has_text_frame and sh2 is not x and sh2.text_frame.text.strip().startswith(('NID Dec 4','NID Dec 3')) and sh2.top<6300000: sh2.top=Emu(y+420000)

def bump(prs):
    """Raise small fonts: table text to 11-14pt by row count, notes to 12pt, chart text to 12pt. Never lowers a size."""
    for s_ in prs.slides:
        for sh in s_.shapes:
            top=sh.top or 0
            if getattr(sh,'has_table',False) and sh.has_table:
                t=sh.table; nr=len(t.rows); nc=len(t.columns)
                tgt=14 if nr<=9 else 13 if nr<=13 else 12
                if nc>10: tgt=min(tgt,11)
                if nc>10 and nr>=18: tgt=10
                avail=6250000-top; rh=int(tgt*1.75*12700)
                while tgt>11 and nr*rh>avail: tgt-=1; rh=int(tgt*1.75*12700)
                for r in t.rows:
                    if r.height<rh and nr*rh<=avail+300000: r.height=Emu(rh)
                    for c in r.cells:
                        for p in c.text_frame.paragraphs:
                            for rn in p.runs:
                                if rn.text.strip() and (rn.font.size is None or rn.font.size.pt<tgt): rn.font.size=Pt(tgt)
            elif getattr(sh,'has_chart',False) and sh.has_chart:
                if sh.name=='NEWCHART': continue
                try: sh.chart.font.size=Pt(12)
                except Exception: pass
            elif sh.has_text_frame and 1000000<top<6500000:
                for p in sh.text_frame.paragraphs:
                    for rn in p.runs:
                        if rn.text.strip() and rn.font.size is not None and rn.font.size.pt<12: rn.font.size=Pt(12)
    return prs

cat_rows=[x for x in load('/tmp/nd/ICM Catchup/*.csv') if x['g1_dayofwork'] in DSET]
def _czrows(v):
    mm=[x for x in v if x['finding']=='0']
    return dict(cl=len({x['unique_id'] for x in v}),ck=len(v),mt=len(v)-len(mm),nm=len(mm),ch=sum(n(x['total_children']) for x in mm),v=sum(n(x['f_vaccinated']) for x in mm),u=sum(n(x['f_un_vaccinated']) for x in mm))
def _czdata(rnd,d):
    rows=[x for x in DATA['icz'] if x['r']==rnd and (d=='ALL' or x['d']==d) and x['y'] in DAYI]
    g=lambda k:sum(x[k] or 0 for x in rows); ck,nm=g('ck'),g('nm')
    return dict(cl=sum(x['cl'] for x in DATA['cup'] if x['r']==rnd and (d=='ALL' or x['d']==d) and x['y'] in DAYI),ck=ck,mt=ck-nm,nm=nm,ch=g('ch'),v=g('v'),u=g('u'))
def catchup_slides(prs,hdr,d,dn):
    cr=D(cat_rows,d); out=[]
    sl=new_slide(prs,hdr,'Catch-up clusters: 0/0 and locked houses · Day-1',f'{CAMP} · monitors re-checked the 0/0 (zero-dose) and locked houses listed by the teams','PART 2 · ICM',dn)
    Z=_czrows([x for x in cr if x['hh_type']=='1']); L=_czrows([x for x in cr if x['hh_type']=='2']); A=_czrows([x for x in cr if x['hh_type'] in('1','2')])
    def col(z): return [fmt(z['cl']),fmt(z['ck']),fmt(z['mt']),pct(z['mt'],z['ck'],1) or '–',fmt(z['nm']),pct(z['nm'],z['ck'],2) or '–',fmt(z['ch']),fmt(z['v']),fmt(z['u'])]
    labs=['Clusters taken','# of HH checked','HH matched','% of HH matched','HH not matched','% of HH not matched','Children in HH not matched','Vaccinated children','Unvaccinated children']
    red={4,5,8}
    rows2=[[labs[i],col(Z)[i],col(L)[i],col(A)[i]] for i in range(9)]
    add_table(sl,['NID Dec by house type','0/0 houses','Locked houses','Total'],rows2,[1750000,950000,950000,900000],top=1250000,rowh=400000,sz=12,left=457200,cellfn=lambda i,j,v:(dict(color=RED,bold=True) if j>=1 and i in red and str(v) not in('0','0.00%','–','0.0%') else None))
    tb(sl,457200,5330000,4500000,600000,'Matched = the monitor confirmed what the team recorded for the 0/0 or locked house. Not matched = the monitor\'s finding differed.',10)
    g=collections.Counter(); ch=collections.Counter(); un=collections.Counter()
    for x in cr:
        if x['finding']=='0' and x['hh_type'] in('1','2'):
            k=(ucname(d,x['uc_name']),x['col_surveyor_name'].strip(),x['designation_title'],'0/0' if x['hh_type']=='1' else 'Locked'); g[k]+=1; ch[k]+=n(x['total_children']); un[k]+=n(x['f_un_vaccinated'])
    items=sorted(g.items(),key=lambda a:(-a[1],a[0][0]))
    hdrs=['UC','Monitor','Designation','House type','HH not matched','Children in HH','Not vaccinated']
    def rws(pg): return [[k[0],k[1],k[2],k[3],v,fmt(ch[k]),fmt(un[k])] for k,v in pg]
    if d=='ALL':
        rd=[]
        for dd in DISTS+[None]:
            rr=[x for x in cr if (dd is None or x['district_name']==dd) and x['hh_type'] in('1','2')]
            nm_=[x for x in rr if x['finding']=='0']
            rd.append([dd.title() if dd else 'Division',len({x['unique_id'] for x in rr}),len(rr),len(nm_),pct(len(nm_),len(rr),2) or '–',len({x['uc_name'] for x in nm_})])
        add_table(sl,['District','Clusters','HH checked','HH not matched','% not matched','UCs with mismatch'],rd,[1100000,900000,1000000,1000000,1000000,1050000],top=1250000,rowh=480000,sz=12,left=5100000,cellfn=lambda i,j,v:(dict(fill='DCE6EE',color=NAVY,bold=True) if rd[i][0]=='Division' else (dict(color=RED,bold=True) if j in(3,5) and int(v)>0 else None)))
        out.append(sl); return out
    if items:
        tb(sl,5100000,1250000,6700000,330000,f'{sum(g.values())} houses not matched in {len({k[0] for k in g})} UCs',15,True,RED)
        add_table(sl,hdrs,rws(items[:10]),[1200000,1050000,1150000,700000,850000,800000,950000],top=1600000,rowh=380000,sz=11,left=5100000)
    else: tb(sl,5100000,1300000,6700000,400000,'All 0/0 and locked houses matched.',16,True,GREEN)
    out.append(sl)
    rest=items[10:]
    pgs_=[rest[i:i+15] for i in range(0,len(rest),15)]
    for pi,pg in enumerate(pgs_,1):
        s2=new_slide(prs,hdr,'UC-wise catch-up houses not matched (continued)'+(f' ({pi}/{len(pgs_)})' if len(pgs_)>1 else '')+' · Day-1',f'{CAMP} · UCs where 0/0 or locked houses did not match','PART 2 · ICM',dn)
        add_table(s2,hdrs,rws(pg),[2200000,2300000,1700000,1100000,1300000,1300000,1300000],top=1300000,rowh=300000,sz=11)
        out.append(s2)
    return out
def ffm_slides(prs,hdr,d,dn):
    N=icm_stats(D(nov_icm,d)); out=[]
    sep_icm=[x for x in load('/tmp/icx/ICM SNID Sep 2026/*.csv') if x['g1_dayofwork'] in DSET]
    camps=[('NID Dec',dec_icm)]+([('SNID Nov',nov_icm)] if 'nov' in CSEL else [])+([('SNID Sep',sep_icm)] if 'sep' in CSEL else [])
    items=[];tots=[]
    for cn_,rows_ in camps:
        g=collections.Counter()
        for x in D(rows_,d):
            f=n(x['notv_fm'])
            if f>0: g[(ucname(d,x['uc_name']),x['col_surveyor_name'].strip(),x['designation_title'],x['g1_aic_name'].strip(),x['g1_team_no'].strip())]+=f
        it=sorted(g.items(),key=lambda a:(-a[1],a[0][0]))
        items+=[(cn_,k,v) for k,v in it]; tots.append((cn_,sum(g.values()),len({k[0] for k in g})))
    summ='  ·  '.join(f'{c}: {int(round(t))} FFM in {u} UCs' for c,t,u in tots)
    pgs_=[items[i:i+14] for i in range(0,len(items),14)] or [[]]
    for pi,pg in enumerate(pgs_,1):
        s=new_slide(prs,hdr,'Fake finger marking (FFM) by UC'+(f' ({pi}/{len(pgs_)})' if len(pgs_)>1 else '')+' · '+DAYTXT,f'{CAMP} and previous campaigns · children found finger-marked but not vaccinated · same days','PART 2 · ICM',dn)
        if pg:
            if pi==1: tb(s,457200,1100000,11300000,300000,summ,14,True,RED if any(t for _,t,_ in tots) else GREEN)
            add_table(s,['Campaign','UC','Monitor','Designation','AIC','Team','FFM children'],[[c,k[0],k[1],k[2],k[3],k[4],int(round(v))] for c,k,v in pg],[1250000,2100000,2100000,1750000,1750000,800000,1150000],top=1450000,rowh=300000,sz=11)
        else: tb(s,457200,1300000,11000000,400000,'No FFM reported in '+', '.join(c for c,_ in camps)+'.',18,True,GREEN)
        out.append(s)
    return out
def div_slides(prs,hdr,dn):
    sep_rows=[x for x in load('/tmp/icx/ICM SNID Sep 2026/*.csv') if x['g1_dayofwork'] in DSET]
    def cnt(rows,fld):
        g=collections.defaultdict(float)
        for x in rows: g[(x['district_name'],x['uc_name'])]+=n(x[fld])
        return {k:v for k,v in g.items() if v>0}
    def below(rows):
        by=collections.defaultdict(list)
        for x in rows: by[(x['district_name'],x['uc_name'])].append(x)
        r=0; m=0
        for k,v in by.items():
            st=icm_stats(v); m+=1
            if st['ch'] and 100*st['vac']/st['ch']<90: r+=1
        return m,r
    def row(rows,dist=None):
        rr=[x for x in rows if dist is None or x['district_name']==dist]
        nt=cnt(rr,'team_miss_house'); tv=cnt(rr,'team_miss_child'); ff=cnt(rr,'notv_fm'); m,b=below(rr)
        return [m,len(nt),int(sum(nt.values())),len(tv),int(sum(tv.values())),len(ff),int(sum(ff.values())),b]
    out=[]
    s1=new_slide(prs,hdr,'ICM findings by district: number of UCs · Day-1',f'{CAMP} · UCs reporting NTs, TVBMCs and FFM, and UCs below 90% recall','PART 2 · ICM',dn)
    def _r(dd=None):
        r=row(dec_icm,dd) if dd else row(dec_icm); return r+[f'{100*r[7]/r[0]:.0f}%' if r[0] else '–']
    body=[[dd.title()]+_r(dd) for dd in DISTS]+[['Division']+_r()]
    cat=D(cat_rows,'ALL')
    def cu(dd):
        r=[x for x in cat if (dd is None or x['district_name']==dd) and x['finding']=='0' and x['hh_type'] in('1','2')]
        return len({x['uc_name'] for x in r}),len(r)
    hd=['District','UCs monitored','UCs with NT','NT (houses)','UCs with TVBMC','TVBMC children','UCs with FFM','FFM children','UCs below 90% recall','% UCs below 90% recall']
    def cf(i,j,v):
        if body[i][0]=='Division': return dict(fill='DCE6EE',color=NAVY,bold=True)
        if j in(2,4,6) and int(v)>0: return dict(color=RED,bold=True)
        if j==8 and int(v)>0: return dict(color=RED,bold=True)
        if j==9 and v not in('0%','–'): return dict(color=RED,bold=True)
    add_table(s1,hd,body,[1250000,1150000,1050000,1050000,1150000,1150000,1050000,1050000,1300000,1350000],top=1350000,rowh=520000,sz=13,cellfn=cf,left=300000)
    tb(s1,457200,5300000,11200000,500000,'UC counts are UCs with at least one NT house, TVBMC child or FFM child in the monitored clusters. Red = reported. UC-wise lists are in the district decks.',11)
    out.append(s1)
    s2=new_slide(prs,hdr,'UCs reporting: comparison with last 2 campaigns · Day-1','Kohat Division · same days compared · UCs with at least one case','PART 2 · ICM',dn)
    def _rc(rnd):
        v=[x['rc'] for x in DATA['uc'] if x['r']==rnd and x.get('rc') is not None]; return len(v),sum(1 for a in v if a<.9)
    sepn={}; 
    for x in DATA['icmn']:
        if x['r']=='SNID Sep 2026' and x['y'] in DAYI:
            k=(x['d'],x['u']); a=sepn.setdefault(k,[0,0]); a[0]+=x['nt']; a[1]+=x['tv']
    Rs=[_rc('SNID Sep 2026')[0],sum(1 for a in sepn.values() if a[0]>0),0,sum(1 for a in sepn.values() if a[1]>0),0,'–',0,_rc('SNID Sep 2026')[1]]
    Rn=row(nov_icm); Rn[0],Rn[7]=_rc('SNID Nov 2026')
    R=[Rs,Rn,row(dec_icm)]
    labs=[('UCs monitored by ICM',0),('UCs reporting NT (team missed house)',1),('UCs reporting TVBMC',3),('UCs reporting FFM',5),('UCs below 90% ICM recall',7)]
    b2=[[l]+[R[c][i] for c in range(3)] for l,i in labs]
    add_table(s2,['Indicator','SNID Sep','SNID Nov','NID Dec'],b2,[4200000,1700000,1700000,1700000],top=1350000,rowh=560000,sz=15,cellfn=lambda i,j,v:(dict(fill='E8F1EE',bold=True) if j==3 else None))
    ct=cu(None); 
    tb(s2,457200,5000000,11200000,500000,f'Catch-up clusters (NID Dec): {ct[1]} 0/0 or locked houses not matched in {ct[0]} UCs.',14,True,RED if ct[1] else GREEN)
    out.append(s2)
    return out
def apply_cmp(prs):
    """drop excluded campaigns from tables (columns) and wording."""
    if len(CSEL)==2: return
    import re as _re
    from pptx.oxml.ns import qn
    ex=[f'SNID {c.title()}' for c in ('sep','nov') if c not in CSEL]
    for s_ in prs.slides:
        for sh in list(s_.shapes):
            if not sh.has_table: continue
            tbl=sh.table; tb_=tbl._tbl; rows=tb_.findall(qn('a:tr'))
            hdrtxt=lambda tr,c:''.join(t.text or '' for t in rows[tr].findall(qn('a:tc'))[c].iter(qn('a:t'))).strip()
            ncol=len(tb_.tblGrid.findall(qn('a:gridCol')))
            cols=[c for c in range(ncol) if any(any(hdrtxt(r,c).startswith(x) for x in ex) for r in range(min(2,len(rows))))]
            if not cols: continue
            grid=tb_.tblGrid; gcs=grid.findall(qn('a:gridCol')); tot=sum(int(g.get('w')) for g in gcs)
            for c in sorted(cols,reverse=True):
                for tr in tb_.findall(qn('a:tr')):
                    tcs=tr.findall(qn('a:tc')); tc=tcs[c]
                    if tc.get('hMerge')=='1':
                        k=c-1
                        while k>=0 and tcs[k].get('hMerge')=='1': k-=1
                        sp=int(tcs[k].get('gridSpan','1'))-1
                        if sp>1: tcs[k].set('gridSpan',str(sp))
                        else: tcs[k].attrib.pop('gridSpan',None)
                        tr.remove(tc)
                    elif int(tc.get('gridSpan','1'))>1:
                        nxt=tcs[c+1]; sp=int(tc.get('gridSpan'))-1
                        old=nxt.find(qn('a:txBody')); new=__import__('copy').deepcopy(tc.find(qn('a:txBody')))
                        if old is not None: nxt.replace(old,new)
                        nxt.attrib.pop('hMerge',None)
                        if sp>1: nxt.set('gridSpan',str(sp))
                        tr.remove(tc)
                    else: tr.remove(tc)
                grid.remove(grid.findall(qn('a:gridCol'))[c])
            gcs=grid.findall(qn('a:gridCol')); rem=sum(int(g.get('w')) for g in gcs)
            for g in gcs: g.set('w',str(int(int(g.get('w'))*tot/rem)))
    # wording
    other=CSEL[0].title()
    keep=f'SNID {other}'
    reps=[('SNID Sep, SNID Nov and NID Dec',f'{keep} and NID Dec'),('SNID Sep, SNID Nov, NID Dec',f'{keep} and NID Dec'),('SNID Sep and SNID Nov',keep),('SNID Sep, SNID Nov',keep),
          ('Comparison with last 2 campaigns','Comparison with last campaign'),('last 2 campaigns','last campaign'),('most recent 3 SIAs','most recent 2 SIAs'),('Compared with SNID Sep and SNID Nov',f'Compared with {keep}'),
          ('compare with SNID Sep and SNID Nov',f'compare with {keep}'),('only SNID Sep and SNID Nov are shown',f'only {keep} is shown')]
    def fx(tf):
        for p in tf.paragraphs:
            for r in p.runs:
                t=r.text
                for a,b in reps:
                    if a in t: t=t.replace(a,b)
                if t!=r.text: r.text=t
    for s_ in prs.slides:
        for sh in s_.shapes:
            if sh.has_text_frame: fx(sh.text_frame)
            if sh.has_table:
                for r_ in sh.table.rows:
                    for c_ in r_.cells: fx(c_.text_frame)
def assemble(d):
    prs,sl,new,aic_sl,team_sl,sl0=build(d)
    # new = [s17,s18,NT pages...,TV pages...,s21]
    s17=new[0]; s21=new[-1]; nc=[x for x in new[1:-1] if any(sh.has_text_frame and sh.text_frame.text.startswith('UCs with no ICM cluster') for sh in x.shapes)]; mid=[x for x in new[1:-1] if all(x is not y for y in nc)]; s18=nc
    import cov as _cov; P1=_cov.part1(d,prs,sl[13],None,DATA,slide4=sl[3])
    ffm_l=ffm_slides(prs,sl[13],d,DN(d))
    order=[sl[0],sl[1],sl[2],sl[3]]+P1+[sl[12],sl[13],sl[14]]+(EXTRA.get(d) or [sl[15]])+[s17]+s18+mid+[s21]+catchup_slides(prs,sl[13],d,DN(d))+ffm_l+(NMX.get(d) or [])+[sl[23],sl[24]]+aic_sl+[sl[29]]+team_sl+[sl[35]]
    if d=='ALL':
        _nm=(NMX.get(d) or [])[:1]
        import divdeck as _dv
        _p1t=_dv.part1_tables(prs,sl[13],DN(d)); _p1c=_dv.part1_charts(prs,sl[13],DN(d))
        _s11,_s12,_s14=_dv.icm_tables(prs,sl[13],DN(d)); _cu=_dv.catchup_table(prs,sl[13],DN(d),D(cat_rows,'ALL')); _aic,_team=_dv.proc_tables(prs,sl[13],DN(d))
        order=[sl[0],sl[1]]+_p1t+[_p1c[0],P1[1],P1[2],_p1c[1],_p1c[2],sl[12],_s11,_s12,EXTRA.get(d)[0] if EXTRA.get(d) else sl[15],_s14]+div_slides(prs,sl[13],DN(d))[:1]+[_cu,sl[23]]+_aic+_team+[sl[35]]
        ffm_l=[]; mid=[]
    _mv=[x for x in mid]+[x for x in ffm_l]
    order=[x for x in order if all(x is not m for m in _mv)]
    _bi=next((i for i,x in enumerate(order) if any(sh.has_text_frame and sh.text_frame.text.startswith('Breakdown of missed children during ICM') for sh in x.shapes)),None)
    if _bi is not None: order=order[:_bi+1]+_mv+order[_bi+1:]
    else: order=order+_mv
    drop=[i for i,x in enumerate(sl0) if all(x is not o for o in order)]
    # reorder first (needs all slides), then drop
    allsl=order+[sl0[i] for i in drop]
    reorder(prs,allsl)
    # drop trailing
    lst=prs.slides._sldIdLst; ids=list(lst)
    for sid in ids[len(order):]:
        prs.part.drop_rel(sid.rId); lst.remove(sid)
    # page numbers
    for k,s_ in enumerate(prs.slides,1):
        for sh in s_.shapes:
            if sh.has_text_frame and sh.name=='TextBox 8' and sh.text_frame.text.strip().isdigit(): set_tf(sh.text_frame,str(k))
    bump(prs); fit_leftover(prs)
    relabel(prs)
    import credit; credit.apply(prs,DAY in('123','1234'),_d3_pending(),dist=d,four=(DAY=='1234'))
    apply_cmp(prs)
    if d=='ALL':
        def _fx(tf):
            for p in tf.paragraphs:
                for r in p.runs:
                    t=r.text
                    if t.startswith('All · '): r.text=t.replace('All · ','Kohat Division · ',1)
                    if t.strip()=='KOHAT': r.text=t.replace('KOHAT','KOHAT DIVISION')
                    elif t.startswith('Kohat · '): r.text=t.replace('Kohat · ','Kohat Division · ',1)
                    if len(DAY)>1 and f'Day-{max(DAY)}  ·' in r.text: r.text=r.text.replace(f'Day-{max(DAY)}  ·',DAYTXT+'  ·')
                    if len(DAY)>1 and f'Day-{max(DAY)} · ' in r.text: r.text=r.text.replace(f'Day-{max(DAY)} · ',DAYTXT+' · ')
                    if ' of this district' in r.text: r.text=r.text.replace(' of this district',' of the division')
                    if 'UCs of this district' in r.text: r.text=r.text.replace('UCs of this district','UCs')
        for s_ in prs.slides:
            for sh in s_.shapes:
                if sh.has_text_frame: _fx(sh.text_frame)
    return prs

if __name__=='__main__':
    for d in sys.argv[1:] or DISTS+['ALL']:
        prs=assemble(d); out=f'/tmp/ermout/{d}_d{DAY}_ess_dec{SFX}.pptx'
        import os; os.makedirs('/tmp/ermout',exist_ok=True); prs.save(out); print(d,len(prs.slides),'saved')
