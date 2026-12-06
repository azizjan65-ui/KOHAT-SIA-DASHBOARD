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
    ax.text(x,y,str(c['year'])[2:],ha='center',va='center',color='white',fontsize=9,fontweight='bold',zorder=6)
ax.set_xlim(min(xs)-.02,max(xs)+.02); ax.set_ylim(min(ys)-.02,max(ys)+.02); ax.set_aspect('equal'); ax.axis('off')
plt.subplots_adjust(0,0,1,1)
os.makedirs(os.path.join(HERE,'maps'),exist_ok=True)
fig.savefig(os.path.join(HERE,'maps','recent_cases.png'),facecolor='white'); 
print((max(xs)-min(xs)+.04)/(max(ys)-min(ys)+.04))
json.dump({str(k):v for k,v in recent.items()},open(os.path.join(HERE,'maps','recent_cases.json'),'w'))
