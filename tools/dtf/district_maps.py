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
for di, nm in enumerate(D):
    fig, ax = plt.subplots(figsize=(7.4, 5.6), dpi=170)
    tehs = sorted({t for a, t, n, r in g['uc'] if a == di}); xs = []; ys = []
    for a, teh, name, rings in g['uc']:
        if a != di: continue
        for r in rings:
            pts = [(x * k, y) for x, y in r]; xs += [p[0] for p in pts]; ys += [p[1] for p in pts]
            ax.add_patch(Polygon(pts, closed=True, fc=TFILL[tehs.index(teh) % 3], ec='white', lw=0.9))
        px = [p[0] for p in pts]; py = [p[1] for p in pts]
        ax.text(sum(px) / len(px), sum(py) / len(py), name.title().replace(' ', '\n', 1) if len(name) > 12 else name.title(), ha='center', va='center', fontsize=4.6, color='#5B6B68')
    for c in cf:
        if c['d'] != di: continue
        col = '#C0392B' if c['cls'] == 'WPV1' else '#E67E22'
        ax.scatter([c['x'] * k], [c['y']], s=300, fc=col, ec='white', lw=2.2, zorder=5)
        ax.text(c['x'] * k, c['y'], str(c['year'])[2:], ha='center', va='center', color='white', fontsize=6.5, fontweight='bold', zorder=6)
    ax.set_xlim(min(xs) - .01, max(xs) + .01); ax.set_ylim(min(ys) - .01, max(ys) + .01); ax.set_aspect('equal'); ax.axis('off')
    plt.subplots_adjust(0, 0, 1, 1)
    f = os.path.join(HERE, 'maps', f'case_{nm}.png'); fig.savefig(f, facecolor='white'); plt.close(fig)
    im = Image.open(f).convert('RGB'); bb = Image.eval(im.convert('L'), lambda v: 255 - v).getbbox()
    im = im.crop((max(bb[0] - 10, 0), max(bb[1] - 10, 0), min(bb[2] + 10, im.size[0]), min(bb[3] + 10, im.size[1])))
    im = im.resize((1000, round(im.size[1] * 1000 / im.size[0]))); im.save(f.replace('.png', '.jpg'), 'JPEG', quality=62, optimize=True); os.remove(f)
    meta[nm] = im.size[0] / im.size[1]
json.dump(meta, open(os.path.join(HERE, 'maps', 'case_maps.json'), 'w'))
print(meta)
