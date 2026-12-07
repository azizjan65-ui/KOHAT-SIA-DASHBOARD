"""Map of the most recent polio case in each district (UC boundaries from surv/geo.json). Writes maps/recent_cases.png and recent_cases.json"""
import json, os, datetime, math
import matplotlib; matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import Polygon
HERE=os.path.dirname(os.path.abspath(__file__)); ROOT=os.path.abspath(os.path.join(HERE,'..','..'))
g=json.load(open(os.path.join(ROOT,'surv','geo.json'))); d=json.load(open(os.path.join(HERE,'dtf_data.json')))
cf=d['confirmed']; D=d['D']
def dt(c): return datetime.datetime.strptime(c['onset'],'%d-%m-%Y')
recent={}
for c in cf:
    if c['d'] not in recent or dt(c)>dt(recent[c['d']]): recent[c['d']]=c
fills=['#CFE3F2','#E5DAF0','#D8EBD3','#F6E3C4','#F3D3D8']
fig,ax=plt.subplots(figsize=(8.6,6.0),dpi=200); ax.set_facecolor('white')
k=math.cos(math.radians(33.4))
xs=[];ys=[]
for di,teh,name,rings in g['uc']:
    for r in rings:
        pts=[(x*k,y) for x,y in r]; xs+= [p[0] for p in pts]; ys+=[p[1] for p in pts]
        ax.add_patch(Polygon(pts,closed=True,fc=fills[di],ec='white',lw=0.7))
# district outline by overlaying thicker edge: draw each UC edge darker is overkill; label districts
import collections
cen=collections.defaultdict(list)
for di,teh,name,rings in g['uc']:
    for r in rings:
        for x,y in r: cen[di].append((x,y))
lab={0:(0,0),1:(0,0),2:(0,0),3:(0,0),4:(0,0)}
for di,pts in cen.items():
    cx=sum(p[0] for p in pts)/len(pts); cy=sum(p[1] for p in pts)/len(pts)
    ax.text(cx*k,cy+0.0,D[di].title().upper() if False else D[di].title(),ha='center',va='center',fontsize=15,fontweight='bold',color='#3C4F4C',alpha=.55)
for di,c in recent.items():
    col='#C0392B' if c['cls']=='WPV1' else '#E67E22'
    x,y=c['x']*k,c['y']
    ax.scatter([x],[y],s=520,marker='o',fc=col,ec='white',lw=2.5,zorder=5)
ax.set_xlim(min(xs)-.02,max(xs)+.02); ax.set_ylim(min(ys)-.02,max(ys)+.02); ax.set_aspect('equal'); ax.axis('off')
plt.subplots_adjust(0,0,1,1)
os.makedirs(os.path.join(HERE,'maps'),exist_ok=True)
fig.savefig(os.path.join(HERE,'maps','recent_cases.png'),facecolor='white'); 
print((max(xs)-min(xs)+.04)/(max(ys)-min(ys)+.04))
json.dump({str(k):v for k,v in recent.items()},open(os.path.join(HERE,'maps','recent_cases.json'),'w'))

# ---- Karak only map: UC names, neighbouring district boundaries, all earlier Karak cases (2026 case is a blinking shape added in build.py)
kc=[c for c in cf if c['d']==1]; kr=recent[1]
kx=[];ky=[]
for di,teh,name,rings in g['uc']:
    if di==1:
        for r in rings:
            for x,y in r: kx.append(x*k); ky.append(y)
mg=0.06
xmin,xmax,ymin,ymax=min(kx)-mg,max(kx)+mg,min(ky)-mg-0.07,max(ky)+mg
fig=plt.figure(figsize=(7.0,7.0*(ymax-ymin)/(xmax-xmin)),dpi=200); ax=fig.add_axes([0,0,1,1])
def cen(r):
    a=0;cx=0;cy=0
    for (x0,y0),(x1,y1) in zip(r,r[1:]+r[:1]):
        f=x0*y1-x1*y0; a+=f; cx+=(x0+x1)*f; cy+=(y0+y1)*f
    return (cx/(3*a),cy/(3*a),abs(a)/2) if a else (r[0][0],r[0][1],0)
norm=lambda t:t.upper().replace(' ','').replace('.','')
dcol={0:'#DCE8F2',1:'#E5DAF0',2:'#DDEBD8',3:'#F3E6CC',4:'#F3DADF'}
for dist in [0,2,3,4,1]:
    ucs=[u for u in g['uc'] if u[0]==dist]
    for di,teh,name,rings in ucs:
        for r in rings: ax.add_patch(Polygon([(x*k,y) for x,y in r],closed=True,fc='none',ec='#6F7F7C',lw=2.6 if dist==1 else 0,zorder=1))
    for di,teh,name,rings in ucs:
        hit=(dist==1 and norm(name)==norm(kr['ucn']))
        fc='#F2C9C4' if hit else (dcol[dist] if dist==1 else '#EEF1F0')
        for r in rings: ax.add_patch(Polygon([(x*k,y) for x,y in r],closed=True,fc=fc,ec='white' if dist==1 else fc,lw=0.8,zorder=2))
import matplotlib.patheffects as pe
from shapely.geometry import Polygon as SP
from shapely.ops import unary_union
for dist in (1,):
    polys=[SP([(x*k,y) for x,y in r]).buffer(0) for u in g['uc'] if u[0]==dist for r in u[3]]
    un=unary_union([p.buffer(0.0008) for p in polys]).buffer(-0.0008)
    for pg in (un.geoms if hasattr(un,'geoms') else [un]):
        ax.plot(*pg.exterior.xy,color='#4F605D',lw=2.6 if dist==1 else 1.8,zorder=4,solid_joinstyle='round')
halo=[pe.withStroke(linewidth=2.4,foreground='white')]
for di,teh,name,rings in g['uc']:
    if di!=1: continue
    r=max(rings,key=lambda r:cen(r)[2]); cx_,cy_,_=cen(r)
    hit=norm(name)==norm(kr['ucn'])
    ax.text(cx_*k,cy_+(0.022 if (hit or norm(name)=='JATTAISMAEELKHEL') else 0),name.split('(')[0].strip().title(),ha='center',va='center',fontsize=8.4 if not hit else 10.5,fontweight='bold' if hit else 'normal',color='#7B241C' if hit else '#2E3F3C',path_effects=halo,zorder=6,wrap=False)
for dist,(nm,px,py) in {0:('Hangu',.42,.9),2:('Kohat',.12,.86)}.items():
    pts=[p for u in g['uc'] if u[0]==dist for r in u[3] for p in r]
for dist,nm in ((0,'HANGU'),(2,'KOHAT')):
    pts=[(x*k,y) for u in g['uc'] if u[0]==dist for r in u[3] for x,y in r if xmin<x*k<xmax and ymin<y<ymax]
    if pts: ax.text(sum(p[0] for p in pts)/len(pts),sum(p[1] for p in pts)/len(pts),nm,ha='center',va='center',fontsize=19,fontweight='bold',color='#8D9B98',alpha=.8,zorder=3)
W_,H_=xmax-xmin,ymax-ymin
for nm,fx,fy in (('BANNU',.075,.44),('LAKKI MARWAT',.40,.10),('MIANWALI\n(Punjab)',.82,.30)):
    ax.text(xmin+W_*fx,ymin+H_*fy,nm,ha='center',va='center',fontsize=15,fontweight='bold',color='#8D9B98',alpha=.8,zorder=3,linespacing=1.0)
for c in kc:
    if c is kr: continue
    ax.scatter([c['x']*k],[c['y']],s=90,marker='o',fc='#C0392B' if c['cls']=='WPV1' else '#E67E22',ec='white',lw=1.6,zorder=7)
ax.set_xlim(xmin,xmax); ax.set_ylim(ymin,ymax); ax.axis('off')
# legend (the 2026 case is drawn on the slide and blinks)
lx,ly=xmin+0.01*(xmax-xmin),ymin+0.03*(ymax-ymin)
ax.add_patch(plt.Rectangle((xmin+(xmax-xmin)*.6,ymin),(xmax-xmin)*.4,(ymax-ymin)*.17,fc='white',ec='#D5DEDC',lw=1,zorder=8,alpha=.95))
for j,(col,lab) in enumerate((('#C0392B','Earlier WPV1 case'),('#E67E22','Polio-compatible case'),('none','2026 case (blinking spot)'))):
    yy=ymin+(ymax-ymin)*(0.125-0.045*j)
    ax.scatter([xmin+(xmax-xmin)*.63],[yy],s=110 if col!='none' else 150,marker='o',fc=col if col!='none' else 'white',ec='#C0392B' if col=='none' else 'white',lw=2.2 if col=='none' else 1,zorder=9)
    ax.text(xmin+(xmax-xmin)*.66,yy,lab,va='center',fontsize=10.5,color='#2E3F3C',zorder=9)
fig.savefig(os.path.join(HERE,'maps','karak_case.png'),facecolor='white')
json.dump({'xmin':xmin,'xmax':xmax,'ymin':ymin,'ymax':ymax,'px':(kr['x']*k-xmin)/(xmax-xmin),'py':(ymax-kr['y'])/(ymax-ymin),'ratio':(xmax-xmin)/(ymax-ymin)},open(os.path.join(HERE,'maps','karak_case.json'),'w'))
print('karak ok',(xmax-xmin)/(ymax-ymin))
