"""Restructure the Post Campaign Review comparison decks (decks/*_pcrc_*.pptx.txt).
Usage (repo root): python3 tools/dtf/pcr2.py [files]   - start from the original decks (not idempotent); run front.py afterwards.
Changes: profile part removed; pre-campaign part starts with AIC/UCMO and team training monitoring, then readiness by campaign and two MPQA slides;
duplicate / low-value slides dropped, tehsil-level and list slides moved to backup, several slides merged into one."""
import sys, os, io, glob, re, json, base64, copy
sys.path.insert(0, os.path.dirname(__file__))
from pcrlib import *
from pptx import Presentation
from pptx.util import Inches
HERE = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.abspath(os.path.join(HERE, '..', '..'))
import aicslide, pcr3, pcr4
from lib import text

def rx(*pats):
    return [re.compile(p, re.I) for p in pats]

def restructure(path, log):
    p = Presentation(io.BytesIO(base64.b64decode(open(path).read())))
    name = os.path.basename(path); area = name.split('_')[0]
    S = list(p.slides); T = [ttl(s) for s in S]
    used = set()
    def find(pat, first=False):
        r = [S[i] for i, t in enumerate(T) if re.search(pat, t, re.I) and id(S[i]) not in used and not t.startswith('#')]
        if first: r = r[:1]
        return r
    def take(pat, first=False):
        r = find(pat, first)
        for s in r: used.add(id(s))
        return r
    def one(pat):
        r = take(pat, True); return r[0] if r else None
    divs = [(i, T[i]) for i in range(len(S)) if T[i].startswith('#')]
    cover, contents = S[0], S[1]
    prof_div = next((S[i] for i, t in divs if re.search('profile', t, re.I) and 'High risk' not in t), None)
    pre_div = next((S[i] for i, t in divs if t.startswith('#Pre-campaign')), None)
    intra_div = next((S[i] for i, t in divs if t.startswith('#Intra-campaign')), None)
    post_div = next((S[i] for i, t in divs if t.startswith('#Post-campaign')), None)
    hra_div = next((S[i] for i, t in divs if t.startswith('#High risk')), None)
    bk_div = next((S[i] for i, t in divs if t.startswith('#Backup')), None)
    for s in (cover, contents, prof_div, pre_div, intra_div, post_div, hra_div, bk_div):
        if s is not None: used.add(id(s))
    # ---- remove
    removed = take(r'^Operational profile') + take(r'^Teams planned by campaign') + take(r'^Key indicators at a glance') + take(r'^Number of UCs flagged')
    # ---- pre-campaign
    team = take(r'^Team training monitoring')
    tr_below = take(r'^Training indicators below'); tr_iss = take(r'^Training issues by'); tr_all = take(r'^All training indicators')
    rd_camp = take(r'^Readiness indicators by campaign')
    rd_teh = take(r'^Readiness indicators by (tehsil|district)')
    rd_iss = take(r'^Readiness issues by') + take(r'^UC-wise readiness issues')
    mp_res = take(r'^MPQA result by'); mp_iss = take(r'^Main issues in intermediate')
    mp_lists = take(r'^UCs (NEEDING|FAILED)')
    # ---- intra
    reach = take(r'^Campaign reach'); cov = take(r'^Coverage % by'); sdc = take(r'^Same-day missed coverage % by')
    msum = take(r'^Missed children summary'); wh = take(r'^What happened to missed children'); top10 = take(r'^Top 10 UCs'); other = take(r'^Other coverages')
    b95 = take(r'^UCs below the 95%'); b40 = take(r'^UCs below the 40%')
    icm_main = take(r'^ICM recall and finger') + take(r'^Recall % by') + take(r'^FM seen % by')
    icm_bk = take(r'^ICM missed children') + take(r'^Map of NTs') + take(r'^Areas monitored') + take(r'^% of areas monitored') + take(r'^ICM clusters')
    # ---- post
    lq_res = take(r'^LQAS result by'); lq_reason = take(r'^LQAS missed children by reason$'); lq_num = take(r'^LQAS missed children by reason: number'); lq_list = take(r'^UCs that did not pass LQAS')
    ms_camp = take(r'^Market survey by campaign'); ms_teh = take(r'^Market survey by tehsil|^Market survey by district')
    ms_rest = take(r'^Finger-marked children at market') + take(r'^Market survey')
    # ---- HRA
    h_over = take(r'^HRA overview'); h_risk = take(r'^Risk by'); h_maps = take(r'^UC risk map'); h_avg = take(r'^Average HRA score')
    h_lists = take(r'^UCs improved') + take(r'^UCs declined') + take(r'^High risk UCs'); h_key = take(r'^HRA key points')
    rest = [s for s in S if id(s) not in used]          # backup slides that already exist
    new_slides = []
    def mk(sl):
        new_slides.append(sl); return sl
    backup = []
    # ---- new: AIC/UCMO training monitoring slide
    camps = aicslide.camps_of(cover)
    tpl_ = team[0] if team else (rd_camp[0] if rd_camp else S[2])
    aic = pcr3.build_aic(p, area, camps, tpl_, log)
    team_cmp = pcr3.build_team_cmp(p, tpl_, tr_all, log) if tr_all else None
    latest = max(camps, key=pcr3.ROUNDS.index) if camps else None
    ls = pcr3.short(latest) if latest else ''
    mp_int = [x for x in mp_lists if re.search(r'NEEDING.*' + re.escape(ls) + r'\b', ttl(x)) and pcr3.tables(x)] if ls else []
    mp_f = [x for x in mp_lists if re.search(r'FAILED.*' + re.escape(ls) + r'\b', ttl(x)) and pcr3.tables(x)] if ls else []
    if mp_int and mp_f: pcr3.merge_mpqa(mp_int[0], mp_f[0])
    elif mp_f and not mp_int: mp_int = mp_f
    for x in mp_int: pcr4.mpqa_result_col(x); pcr4.shrink_mpqa(x); pcr4.mpqa_legend(x)
    for x in mp_res + mp_iss: pcr4.mpqa_legend(x)
    dsl = None
    if area == 'ALL':
        _a = pcr4.aic_d(p, tpl_, camps, log); _t = pcr4.team_d(p, tpl_, camps, team[0] if team else None, log); _i = pcr4.team_ind_d(p, tpl_, camps, log); _r = pcr4.ready_d(p, tpl_, rd_camp, rd_teh, camps, log)
        dsl = ([_a] if _a is not None else []) + [x for x in (_t, _i, _r) if x is not None]
    # ---- readiness issues (merged into one backup slide when they fit)
    mrg = None
    # ---- MPQA: two slides (result by tehsil; main issues), UC lists to backup
    # ---- merged UC lists below benchmark
    def merge_or_keep(lst, title):
        if len(lst) > 1:
            m = stack(p, lst, title)
            if m is not None: return [m]
            log.append('not merged: ' + title)
        return lst
    m95 = merge_or_keep(b95, T[S.index(b95[0])] if b95 else '')
    m40 = merge_or_keep(b40, T[S.index(b40[0])] if b40 else '')
    # ---- LQAS and market survey: one slide each
    lq = pcr3.build_lqas(p, lq_res[0] if lq_res else tpl_, area, camps, log)
    if lq is None and lq_res and lq_reason:
        lq = stack(p, lq_res[:1] + lq_reason[:1] + lq_list[:1], 'LQAS: result, missed children by reason and UCs that did not pass', smin=0.5)
        if lq is None: log.append('lqas not merged')
    ms = None
    if ms_camp:
        ms = pcr3.build_ms(p, ms_camp[0], area, ms_camp, ms_teh, log)
        if ms is None: log.append('market survey not built')
    # ---- HRA: two slides
    hA = stack(p, h_over[:1] + h_risk[:1], 'HRA: UC risk overview and movement by ' + ('district' if area == 'ALL' else 'tehsil'), smin=0.6) if h_over else None
    _t = hA if hA is not None else ((h_risk[0] if h_risk else h_over[0]) if h_over else None)
    if _t is not None: pcr3.declined_card(_t, h_lists, area, bottom=hA is None)
    hB = None
    mp2 = h_maps[-2:]
    if mp2:
        hB = new_slide(p, mp2[0], 'HRA: UC risk maps and average score')
        wmap = 12.45 / len(mp2); y2 = 1.2
        bots = []
        for k, m in enumerate(mp2):
            mm = re.search(r'((?:SNID|NID) (?:Apr|May|Sep|Nov|Dec) 2026)', ttl(m))
            if mm: text(hB, 0.45 + k * wmap, 1.15, wmap - 0.1, 0.3, mm.group(1), 13, True, 'teal')
            r = place(hB, m, 0.45 + k * wmap, 1.5, wmap - 0.1, 3.3, notes=False); bots.append(r[0])
        yb = max(bots) + 0.05
        if h_avg: place(hB, h_avg[0], 0.45, yb, 6.2, 6.95 - yb)
        if h_key: place(hB, h_key[0], 6.85, yb, 6.05, 6.95 - yb)
        if area == 'ALL': pcr4.fix_hra(hB)
    icm_p = pcr3.build_icm(p, icm_main[0], area, camps, 'pa', log) if (icm_main and camps) else []
    icm_m = pcr3.build_icm(p, icm_main[0], area, camps, 'ma', log) if (icm_main and camps) else []
    for x in msum + icm_main[:1]: pcr4.fit_table(x)
    # ---- final order
    cons = {id(x) for x in removed}
    order = [cover, contents]
    if pre_div is not None: order.append(pre_div)
    if dsl and len(dsl) == 4: order += dsl
    else:
        if aic is not None: order.append(aic)
        order += team[:1] + ([team_cmp] if team_cmp is not None else []) + rd_camp
    order += mp_res + mp_int + mp_iss
    if intra_div is not None: order.append(intra_div)
    order += reach + msum + wh + top10 + other + m95 + m40 + icm_main[:1] + icm_p + icm_m
    if m95 and len(b95) > 1 and m95[0] not in b95: cons |= {id(x) for x in b95}
    if m40 and len(b40) > 1 and m40[0] not in b40: cons |= {id(x) for x in b40}
    if post_div is not None: order.append(post_div)
    if lq is not None:
        order.append(lq); cons |= {id(x) for x in lq_res[:1] + lq_reason[:1] + lq_list[:1]}
    else: order += lq_res + lq_reason + lq_list
    if ms is not None:
        order.append(ms); cons |= {id(x) for x in ms_camp + ms_teh[:1]}
    else: order += ms_camp + ms_teh[:1]
    if hra_div is not None: order.append(hra_div)
    if hA is not None:
        order.append(hA); cons |= {id(h_over[0])} | ({id(h_risk[0])} if h_risk else set())
    else: order += h_over[:1] + h_risk[:1]
    if hB is not None:
        order.append(hB); cons |= {id(x) for x in mp2} | ({id(h_avg[0])} if h_avg else set()) | ({id(h_key[0])} if h_key else set())
    else: order += h_maps[:2] + h_avg[:1] + h_key[:1]
    reorder(p, order)
    return p, area

def finish(p, path):
    # dividers: renumber (profile part removed)
    n = 0
    for sl in p.slides:
        if is_divider(sl):
            tx = [sh for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
            if tx[0].text_frame.text.strip().isdigit(): n += 1; settext(tx[0], str(n))
    for sl in p.slides:
        if is_divider(sl) and ttl(sl).startswith('#Pre-campaign'):
            tx = [sh for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
            settext(tx[2], 'AIC/UCMO and team training, NEAP readiness and MPQA')
    # contents: drop the profile group, renumber
    c = p.slides[1]; shs = list(c.shapes); items = shs[6:]
    groups = [items[i:i + 4] for i in range(0, len(items), 4)]
    if len(groups) == 5:
        for e in groups[0]: e._element.getparent().remove(e._element)
        groups = groups[1:]
        for gi, g in enumerate(groups):
            for k, e in enumerate(g):
                e.top = Inches(1.25 + gi * 1.15 + (0.52 if k == 3 else 0))
            settext(g[1], str(gi + 1))
        settext(groups[-1][3], 'UC risk movement and key points by campaign')
        settext(groups[0][3], 'AIC/UCMO and team training, NEAP readiness and MPQA')
    renumber(p)
    buf = io.BytesIO(); p.save(buf); open(path, 'w').write(base64.b64encode(buf.getvalue()).decode())

if __name__ == '__main__':
    fs = sorted(glob.glob(os.path.join(ROOT, 'decks', '*_pcrc_*.pptx.txt'))) if len(sys.argv) < 2 else sys.argv[1:]
    for f in fs:
        log = []
        p, area = restructure(f, log)
        finish(p, f)
        print(os.path.basename(f), len(p.slides._sldIdLst), '; '.join(log), flush=True)
