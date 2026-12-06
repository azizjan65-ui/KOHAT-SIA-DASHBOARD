"""Spot map of polio cases for each district (UC boundaries from surv/geo.json). Writes maps/case_<DISTRICT>.jpg and maps/case_maps.json"""
import json, os, math
import matplotlib; matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import Polygon
from PIL import Image
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.abspath(os.path.join(HERE, '..', '..'))
g = json.load(open(os.path.join(ROOT, 'surv', 'geo.json'))); d = json.load(open(os.path.join(HERE, 'dtf_data.json')))
D = d['D']; cf = d['confirmed']; k = math.cos(math.radians(33.4))
TFILL = ['#DCEBE6', '#EAF1D9', '#E6E0F0']
meta = {}
import mapbase as mb
for di, nm in enumerate(D):
    fig, ax = plt.subplots(figsize=(7.4, 5.6), dpi=200)
    cen, xs, ys = mb.draw(ax, nm); m = 0.03
    xl = (min(xs) - m, max(xs) + m); yl = (min(ys) - m, max(ys) + m)
    mb.label_uc(ax, None, nm, size=7.5, dy=0.011); mb.label_districts(ax, nm, xl, yl)
    for c in cf:
        if c['d'] != di: continue
        col = '#C0392B' if c['cls'] == 'WPV1' else '#E67E22'
        ax.scatter([c['x'] * k], [c['y']], s=300, fc=col, ec='white', lw=2.2, zorder=7)
    ax.set_xlim(*xl); ax.set_ylim(*yl); ax.set_aspect('equal'); ax.axis('off')
    plt.subplots_adjust(0, 0, 1, 1)
    f = os.path.join(HERE, 'maps', f'case_{nm}.png'); fig.savefig(f, facecolor='white'); plt.close(fig)
    im = Image.open(f).convert('RGB'); bb = Image.eval(im.convert('L'), lambda v: 255 - v).getbbox()
    im = im.crop((max(bb[0] - 10, 0), max(bb[1] - 10, 0), min(bb[2] + 10, im.size[0]), min(bb[3] + 10, im.size[1])))
    im = im.resize((1100, round(im.size[1] * 1100 / im.size[0]))); im.save(f.replace('.png', '.jpg'), 'JPEG', quality=58, optimize=True); os.remove(f)
    meta[nm] = im.size[0] / im.size[1]
json.dump(meta, open(os.path.join(HERE, 'maps', 'case_maps.json'), 'w'))
print(meta)
