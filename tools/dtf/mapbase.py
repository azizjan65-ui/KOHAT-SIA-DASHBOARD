"""Shared base map: UC polygons, clear UC boundaries and names, district outlines and names (also neighbouring districts)."""
import json, os, math, collections
from matplotlib.patches import Polygon
import matplotlib.patheffects as pe
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.abspath(os.path.join(HERE, '..', '..'))
D5 = ['HANGU', 'KARAK', 'KOHAT', 'KURRAM', 'ORAKZAI']
_g = None
def geo():
    global _g
    if _g is None: _g = json.load(open(os.path.join(ROOT, 'surv', 'geo.json')))
    return _g
K = math.cos(math.radians(33.4))
HALO = [pe.withStroke(linewidth=2.2, foreground='white')]
def _edges(rings):
    cnt = collections.Counter(); seg = {}
    for r in rings:
        n = len(r)
        for i in range(n):
            a = (round(r[i][0], 4), round(r[i][1], 4)); b = (round(r[(i + 1) % n][0], 4), round(r[(i + 1) % n][1], 4))
            if a == b: continue
            kk = tuple(sorted((a, b))); cnt[kk] += 1; seg[kk] = (r[i], r[(i + 1) % n])
    es = [k for k, v in cnt.items() if v == 1]
    par = {}
    def f(x):
        while par.setdefault(x, x) != x: par[x] = par[par[x]]; x = par[x]
        return x
    for a, b in es: par[f(a)] = f(b)
    comp = collections.Counter(f(a) for a, b in es)
    return [seg[k] for k in es if comp[f(k[0])] >= 110]
def draw(ax, area, uc_names=True, name_size=7.5, fills=None):
    """Draws the map; returns (cen {(district, normname): (x, y)}, xs, ys of the focus area)."""
    g = geo(); fills = fills or ['#DCEBE6', '#EAF1D9', '#E6E0F0', '#F3E7D3', '#E1E7F2']
    tehs = {}
    xs = []; ys = []; cen = {}
    per = collections.defaultdict(list)
    for di, teh, name, rings in g['uc']:
        dn = D5[di]; focus = area == 'ALL' or dn == area
        tehs.setdefault(di, sorted({t for a, t, n, r in g['uc'] if a == di}))
        if area == 'ALL': fc = fills[di]
        elif focus: fc = ['#DCEBE6', '#EAF1D9', '#E6E0F0'][tehs[di].index(teh) % 3]
        else: fc = '#EDEFEF'
        allp = []
        for r in rings:
            pts = [(x * K, y) for x, y in r]; allp += pts
            ax.add_patch(Polygon(pts, closed=True, fc=fc, ec='#7D918D' if focus else '#C9D0CF', lw=0.9 if focus else 0.5, zorder=1))
            if focus: xs += [q[0] for q in pts]; ys += [q[1] for q in pts]
            per[di].append(r)
        c = (sum(q[0] for q in allp) / len(allp), sum(q[1] for q in allp) / len(allp)); cen[(dn, ''.join(ch for ch in name.lower() if ch.isalnum()))] = c
    # district outlines
    for di, rings in per.items():
        for a, b in _edges(rings):
            ax.plot([a[0] * K, b[0] * K], [a[1], b[1]], color='#2B3F3C' if (area == 'ALL' or D5[di] == area) else '#9AA6A4', lw=2.0 if (area == 'ALL' or D5[di] == area) else 1.2, solid_capstyle='round', zorder=3)
    return cen, xs, ys
def label_uc(ax, g_area, area, size=7.5, dy=0.0):
    g = geo()
    for di, teh, name, rings in g['uc']:
        if D5[di] != area: continue
        pts = [(x * K, y) for r in rings for x, y in r]
        nm = name.title(); nm = nm.replace(' ', '\n', 1) if len(nm) > 12 else nm
        ax.text(sum(p[0] for p in pts) / len(pts), sum(p[1] for p in pts) / len(pts) - dy, nm, ha='center', va='top' if dy else 'center', fontsize=size, color='#1B2B29', zorder=4, path_effects=HALO)
def label_districts(ax, area, xlim=None, ylim=None, avoid=None):
    g = geo(); per = collections.defaultdict(list)
    for di, teh, name, rings in g['uc']:
        for r in rings: per[di] += [(x * K, y) for x, y in r]
    for di, pts in per.items():
        cx = sum(p[0] for p in pts) / len(pts); cy = sum(p[1] for p in pts) / len(pts)
        if area == 'ALL' and avoid:
            cands = [(sum(x * K for x, y in r) / len(r), sum(y for x, y in r) / len(r)) for dj, t, n, rs in g['uc'] if dj == di for r in rs[:1]]
            wd = xlim[1] - xlim[0]; ht = ylim[1] - ylim[0]
            def sc(c):
                e = min(c[0] - xlim[0] - 0.09 * wd, xlim[1] - c[0] - 0.09 * wd, c[1] - ylim[0] - 0.05 * ht, ylim[1] - c[1] - 0.05 * ht)
                if e < 0: return -1
                return min((c[0] - a[0]) ** 2 + (c[1] - a[1]) ** 2 for a in avoid)
            cx, cy = max(cands, key=sc)
        focus = area == 'ALL' or D5[di] == area
        if area != 'ALL' and xlim and not focus:
            # neighbour: put the name at the nearest in-view point of that district
            ins = [p for p in pts if xlim[0] < p[0] < xlim[1] and ylim[0] < p[1] < ylim[1]]
            if len(ins) < 20: continue
            cx = sum(p[0] for p in ins) / len(ins); cy = sum(p[1] for p in ins) / len(ins)
        if area != 'ALL' and focus:
            ax.text(xlim[0] + (xlim[1] - xlim[0]) * 0.02, ylim[1] - (ylim[1] - ylim[0]) * 0.02, D5[di].title() + ' district', ha='left', va='top', fontsize=13, fontweight='bold', color='#0B3C3A', zorder=6, path_effects=HALO); continue
        ax.text(cx, cy, D5[di].title(), ha='center', va='center', fontsize=(15 if avoid else 17) if area == 'ALL' else 11, fontweight='bold', color='#1B2B29' if avoid else ('#3C4F4C' if area == 'ALL' else '#6C7977'), alpha=1 if avoid else (.5 if area == 'ALL' else .9), style='normal' if area == 'ALL' else 'italic', zorder=9 if avoid else (2 if area == 'ALL' else 6), path_effects=HALO if (area != 'ALL' or avoid) else None)
