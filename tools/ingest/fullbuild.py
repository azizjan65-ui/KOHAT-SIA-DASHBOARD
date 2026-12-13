import sys; sys.path.insert(0,'/home/claude')
from ermbuild import *
import glob
cat_rows=[x for x in load('/tmp/nd/ICM Catchup/*.csv') if x['g1_dayofwork'] in DSET]
SEPR=[x for x in DATA['icm'] if x['r']=='SNID Sep 2026' and x['y'] in DAYI]
def tkey(t): return norm(t)
def tdisp(d,u,t):
    v=UCLIST[d].get(norm(u));return v[1] if v else t.title()
def pgs(prs): return len(prs.slides)
def title_of(s):
    for sh in s.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip(): return sh.text_frame.text.strip()
    return ''
def sep_stats(d,tk=None):
    rr=[x for x in SEPR if x['d']==d and (tk is None or tkey(x['t'])==tk)]
    g=lambda k:sum((x.get(k) or 0) for x in rr)
    return dict(cl=g('cl'),ch=g('seen'),vac=g('vac'),miss=g('seen')-g('vac'),seen=g('ts'),fm=g('fm'),nt=g('nt'),tv=g('tv'),na=g('away'),ref=g('ref'),ma=g('ma'),pa=g('pa'))
def dec_stats(rows):
    s=icm_stats(rows); byc=collections.defaultdict(list)
    for x in rows: byc[x['unique_id']].append(x)
    s['ma']=sum(1 for v in byc.values() if sum(n(x['team_miss_house']) for x in v)>0)
    s['pa']=sum(1 for v in byc.values() if (lambda tv,aw,rf:(tv+aw+rf>=3 and tv>=1))(sum(n(x['team_miss_child']) for x in v),sum(n(x['child_away']) for x in v),sum(n(x['refusal']) for x in v)))
    return s
def extras(d,prs):
    tmpl=list(prs.slides)[2]  # header template
    dn=d.title(); out={}
    di=D(dec_icm,d); ni=D(nov_icm,d)
    teh=sorted({x['tehsil_name'] for x in di}|{x['tehsil_name'] for x in ni})
    groups=[(dn.upper()+' DISTRICT TOTAL',None)]
    def trio(tk,t):
        f=lambda rows:[x for x in rows if tk is None or tkey(x['tehsil_name'])==tk]
        return [sep_stats(d,tk),dec_stats(f(ni)) if False else dec_stats(f(ni)),dec_stats(f(di))]
    P=[trio(tk,t) for t,tk in groups]
    ncol=1+3*len(groups); sz=9 if len(groups)<=4 else 8
    colw=[2300000]+[int((11300000-2300000)/(3*len(groups)))]*(3*len(groups))
    def hdr(): 
        return ['INDICATORS']+sum([[('TEHSIL '+t.upper()) if tk else t,'',''] for t,tk in groups],[])
    def mk(title,sub,rows,pg):
        sl=new_slide(prs,tmpl,title,sub,'PART 2 · ICM',d,pg)
        h2=['']+['SNID Sep','SNID Nov','NID Dec']*len(groups)
        t=add_table(sl,hdr(),[h2]+rows,colw,top=1188720,rowh=290000,sz=sz)
        for g in range(len(groups)): t.cell(0,1+3*g).merge(t.cell(0,3+3*g))
        for j in range(ncol):
            c=t.cell(1,j); c.fill.solid(); c.fill.fore_color.rgb=RGBColor.from_string('DCE6F2')
            for p in c.text_frame.paragraphs:
                for r in p.runs: r.font.bold=True; r.font.color.rgb=RGBColor.from_string(NAVY)
        return sl
    pc=lambda a,b:pct(a,b,1)
    r21=[('Clusters taken',lambda s:fmt(s['cl'])),('Children checked on recall',lambda s:fmt(s['ch'])),('Vaccinated on recall',lambda s:fmt(s['vac'])),('Recall %',lambda s:pc(s['vac'],s['ch'])),('FM seen %',lambda s:pc(s['fm'],s['seen'])),('Poorly covered areas',lambda s:fmt(s['pa'])),('Missed areas',lambda s:fmt(s['ma'])),('TVBMC children',lambda s:fmt(s['tv']))]
    out['s21']=mk('ICM recall · Day-1',f'Recall and finger-mark check · {dn} · Day-1 of SNID Sep, SNID Nov and NID Dec',[[nm]+[f(s) for tr in P for s in tr] for nm,f in r21],0)
    r22=[('Total missed',lambda s:fmt(s['miss'])),('NA (children away)',lambda s:fmt(s['na'])),('% of NA',lambda s:pc(s['na'],s['miss'])),('Ref (refusals)',lambda s:fmt(s['ref'])),('% of Ref',lambda s:pc(s['ref'],s['miss'])),('# of HH missed by team',lambda s:fmt(s['nt'])),('TVBMCs',lambda s:fmt(s['tv'])),('% of TVBMCs',lambda s:pc(s['tv'],s['miss']))]
    out['s22']=mk('ICM missed children % · Day-1',f'What the monitors found missed · {dn} · Day-1 of SNID Sep, SNID Nov and NID Dec',[[nm]+[f(s) for tr in P for s in tr] for nm,f in r22],0)
    # FM seen UCs
    byuc=collections.defaultdict(list)
    for x in di: byuc[x['uc_name']].append(x)
    lo=sorted([(100*icm_stats(v)['fm']/max(1,icm_stats(v)['seen']),ucname(d,u),tdisp(d,u,v[0]['tehsil_name'])) for u,v in byuc.items() if icm_stats(v)['seen'] and 100*icm_stats(v)['fm']/icm_stats(v)['seen']<90])
    sl=new_slide(prs,tmpl,'UCs below the 90% benchmark on finger-mark seen · Day-1',f'{CAMP} · {len(lo)} UCs, lowest first',  'PART 2 · ICM',d,0)
    if lo: add_table(sl,['UC','Tehsil','District','FM seen %'],[[u,t,dn,f'{v:.1f}%'] for v,u,t in lo[:12]],[3600000,2800000,2200000,1800000],sz=11,cellfn=lambda i,j,v:{'color':RED,'bold':True} if j==3 else None)
    else: tb(sl,457200,1300000,11000000,400000,'Every UC met the 90% benchmark on finger-mark seen on Day-1.',14,True,GREEN)
    out['s26']=sl
    # areas monitored
    A=[x for x in DATA['icma'] if x['r']==CAMP and x['d']==d]
    gr=[(dn.upper()+' DISTRICT TOTAL',A)]
    def ar(L):
        tot=sum(x['tot'] for x in L);mon=sum(x['mon'] for x in L)
        return [len(L),sum(1 for x in L if x['assessed']),sum(1 for x in L if not x['assessed']),tot,mon,pct(mon,tot,1),tot-mon]
    labs=['UCs in the NEAP file','UCs assessed by ICM','UCs not assessed','Total areas (AICs) in NEAP','Areas monitored','% of areas monitored','Areas not monitored']
    vals=[ar(L) for _,L in gr]
    sl=new_slide(prs,tmpl,'Areas monitored by ICM · Day-1',f'{CAMP} · areas (AICs) in the NEAP monitored by the monitors','PART 2 · ICM',d,0)
    add_table(sl,['INDICATORS']+[('TEHSIL '+t.upper()) if i<len(gr)-1 else t for i,(t,_) in enumerate(gr)],[[labs[k]]+[str(v[k]) for v in vals] for k in range(7)],[3000000]+[int(8300000/len(gr))]*len(gr),sz=11)
    out['s33']=sl
    nm=sorted([x for x in A if x['miss']],key=lambda x:(-len(x['miss']),x['u']))
    tb(sl,457200,4000000,11000000,300000,f'{len(nm)} UCs have areas not monitored. The UC-wise list follows.' if nm else 'All areas were monitored.',12,True,'1F2A37')
    pages=[nm[i:i+13] for i in range(0,len(nm),13)] or []
    out['s34']=[]
    for k,pg in enumerate(pages,1):
        sl=new_slide(prs,tmpl,f'UC-wise areas not monitored ({k}/{len(pages)}) · Day-1',f'{CAMP} · UCs with areas not monitored or partly monitored','PART 2 · ICM',d,0)
        add_table(sl,['District','Tehsil','UC','Total areas','Monitored','Not monitored','Status','Area numbers not monitored'],[[dn,tdisp(d,x['u'],x['t']),x['u'],x['tot'],x['mon'],len(x['miss']),'Partly monitored' if x['mon'] else 'Not monitored',', '.join(map(str,x['miss']))] for x in pg],[1100000,1700000,2200000,900000,950000,1050000,1500000,1900000],sz=10,rowh=290000)
        out['s34'].append(sl)
    # 0/0 and locked
    cr=D(cat_rows,d); sl=new_slide(prs,tmpl,'0/0 and locked house clusters · Day-1',f'{CAMP} · summary by house type','PART 2 · ICM',d,0)
    rows=[]
    for lab,f in (('0/0 houses',lambda x:x['hh_type']=='1'),('Locked houses',lambda x:x['hh_type']=='2'),('All houses',lambda x:x['hh_type'] in('1','2'))):
        v=[x for x in cr if f(x)]; mm=[x for x in v if x['finding']=='0']
        rows.append([lab,len({x['unique_id'] for x in v}),len(v),len(v)-len(mm),len(mm),pct(len(mm),len(v),2) if v else '–',pct(len(v)-len(mm),len(v),1) if v else '–'])
    add_table(sl,['House type','Clusters taken','HH checked','HH matched','HH not matched','% not matched','% matched'],rows,[2400000,1500000,1500000,1500000,1600000,1500000,1400000],sz=12,rowh=380000)
    out['s38']=sl
    mm=[x for x in cr if x['finding']=='0' and x['hh_type'] in('1','2')]
    g=collections.Counter((ucname(d,x['uc_name']),x['tehsil_name'],x['col_surveyor_name'].strip(),x['designation_title'],'0/0' if x['hh_type']=='1' else 'Locked') for x in mm)
    sl=new_slide(prs,tmpl,'UC-wise list of mismatched households · Day-1',f'{CAMP} · UCs where 0/0 or locked houses did not match','PART 2 · ICM',d,0)
    if g: add_table(sl,['District','Tehsil','UC','Monitor','Designation','House type','HH not matched'],[[dn,tdisp(d,k[0],k[1]),k[0],k[2],k[3],k[4],v] for k,v in sorted(g.items(),key=lambda a:-a[1])[:13]],[1100000,1700000,2200000,2000000,1500000,1200000,1400000],sz=10)
    else: tb(sl,457200,1300000,11000000,400000,'All 0/0 and locked houses matched on Day-1.',14,True,GREEN)
    out['s39']=sl
    return out

def full(d):
    prs=assemble(d)
    from pptx.opc.packuri import PackURI
    _keep=[prs.part.related_part(sid.rId) for sid in prs.slides._sldIdLst]
    for _k,_p in enumerate([p for p in prs.part.package.iter_parts() if re.match(r'/ppt/slides/slide\d+\.xml$',str(p.partname)) and all(p is not q for q in _keep)]): _p.partname=PackURI(f'/ppt/slides/orphan{_k}.xml')
    prs.part.rename_slide_parts([sid.rId for sid in prs.slides._sldIdLst]); sl=list(prs.slides); ex=extras(d,prs)
    byt={}
    for s_ in sl:
        byt.setdefault(title_of(s_),s_)
    cur=list(prs.slides)[:len(sl)]
    def find(pat): 
        for s_ in cur:
            if re.search(pat,title_of(s_)): return s_
    # order: keep existing, insert extras
    order=[]
    for s_ in cur:
        t=title_of(s_)
        order.append(s_)
        if re.match(r'^PART 2',t) or re.search(r'Summary of ICM performance|Breakdown of missed children during ICM',t) and False: pass
    # insert 21,22 after 'Breakdown of missed' slide; 26 after 'Share of UCs below 90%'; rest after 'Issues identified by cadre'
    def ins(after_pat,new,last=False):
        idx=[i for i,s_ in enumerate(order) if re.search(after_pat,title_of(s_))]
        if idx:
            i=idx[-1] if last else idx[0]; order[i+1:i+1]=new; return
        order.extend(new)
    ins(r'Breakdown of missed children during ICM',[ex['s21'],ex['s22']])
    ins(r'Share of UCs below 90% ICM recall',[ex['s26']])
    ins(r'Surveyors with no missed children|Issues identified by cadre',[ex['s33']]+ex['s34']+[ex['s38'],ex['s39']],last=True)
    allsl=order+[s_ for s_ in list(prs.slides) if all(s_ is not o for o in order)]
    reorder(prs,allsl)
    for k,s_ in enumerate(prs.slides,1):
        for sh in s_.shapes:
            if sh.has_text_frame and sh.name=='TextBox 8' and sh.text_frame.text.strip().isdigit(): set_tf(sh.text_frame,str(k))
    bump(prs)
    prs.part.rename_slide_parts([sid.rId for sid in prs.slides._sldIdLst])
    relabel(prs)
    return prs
if __name__=='__main__':
    import os
    for d in sys.argv[1:] or DISTS:
        prs=full(d); out=f'/tmp/ermout/{d}_d{DAY}_full_dec.pptx'; prs.save(out); print(d,len(prs.slides),'saved')
