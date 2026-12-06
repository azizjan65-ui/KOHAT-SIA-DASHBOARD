"""AIC/UCMO training monitoring slide for the Post Campaign Review comparison decks (latest campaign in the deck that has data)."""
import os, re, json
from lib import *
from pcrlib import new_slide, ttl
ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..'))
_dec = json.JSONDecoder(); _src = open(os.path.join(ROOT, 'index.html')).read()
def _arr(key):
    i = _src.find('"%s":' % key) + len(key) + 3
    return _dec.raw_decode(_src[i:])[0]
MON = [m for m in _arr('mon') if m['Source'] == 'AIC/UCMO training']
AICT = _arr('aict')
ROUNDS = ['NID Apr 2026', 'SNID May 2026', 'SNID Sep 2026', 'SNID Nov 2026', 'NID Dec 2026']

def camps_of(cover):
    t = ' '.join(sh.text_frame.text for sh in cover.shapes if sh.has_text_frame)
    out = []
    for m in re.finditer(r'((?:SNID|NID) (?:Apr|May|Sep|Nov|Dec))', t):
        r = m.group(1) + ' 2026'
        if r not in out: out.append(r)
    return out

def build(p, area, camps, tpl, log):
    where = 'Kohat Division' if area == 'ALL' else area.title()
    key = 'DIVISION' if area == 'ALL' else area.upper()
    have = [c for c in camps if any(m['Round'] == c and m['District'] == key for m in MON)]
    latest = max(camps, key=ROUNDS.index) if camps else None
    if not have:
        sl = new_slide(p, tpl, 'AIC/UCMO training monitoring')
        callout(sl, 0.6, 2.0, 12.1, 1.2, [[(f'No AIC/UCMO training monitoring data is available for {where} in the campaigns of this comparison.', {'size': 14})]], 'No data', 'gold')
        log.append('aic: no data'); return sl
    c = max(have, key=ROUNDS.index); cs = c.replace(' 2026', '')
    rows = {m['Indicator']: m for m in MON if m['Round'] == c and m['District'] == key}
    sl = new_slide(p, tpl, f'AIC/UCMO training monitoring: {cs}')
    sess = rows.get('Sessions monitored', {}).get('N'); part = rows.get('Participants', {}).get('N'); fem = rows.get('Female participants %', {}).get('Pct')
    ks = [(f'{sess:,}' if sess is not None else '–', 'Sessions monitored', None), (f'{part:,}' if part is not None else '–', 'Participants', None),
          (f'{fem*100:.0f}%' if fem is not None else '–', 'Female participants', 'benchmark 50%')]
    for i, (v, l, s) in enumerate(ks): kpi(sl, 0.45 + i * 2.75, 1.2, 2.6, 1.15, v, l, s)
    ind = [(k, m) for k, m in rows.items() if k not in ('Sessions monitored', 'Participants', 'Female participants %')]
    tb = []
    for k, m in ind:
        v = m['Pct']; n = m['N'] or 0
        tb.append([k, (f'{v*100:.0f}%' if v is not None else '–', tone(v, 0.9, 0.6) if v is not None else {}), f'{round(v * n)} of {n}' if v is not None else '–'])
    text(sl, 0.45, 2.55, 8.0, 0.3, 'Training indicators: share of monitored sessions meeting each requirement', 13, True, 'teal')
    table(sl, 0.45, 2.9, 8.0, ['Indicator', 'Sessions meeting it', 'Sessions'], tb, [4.2, 2.2, 1.6], row_h=0.36, head_h=0.38, size=12, head_size=11, align=['l', 'c', 'c'], first_bold=False)
    below = [(k, m) for k, m in ind if m['Pct'] is not None and m['Pct'] < 0.9999]
    iss = [[(f"{k}: {m['Pct']*100:.0f}% ({round((1 - m['Pct']) * m['N'])} of {m['N']} sessions did not have it)", {'size': 12})] for k, m in sorted(below, key=lambda z: z[1]['Pct'])] or [[('No issues were reported: every indicator was met in every monitored session.', {'size': 12})]]
    if fem is not None and fem < 0.5: iss.append([(f'Female participants were {fem*100:.0f}% of attendees (benchmark 50%).', {'size': 12})])
    callout(sl, 8.7, 2.55, 4.2, 3.0, iss, 'Issues reported', 'fail' if below else 'pass', size=12)
    # duration: recorded for NID Dec sessions only
    du = [x['du'] for x in AICT if x['r'] == c and (area == 'ALL' or x['D'] == key) and x.get('du') is not None]
    if du:
        sh = sum(1 for d in du if d < 180); mid = sum(1 for d in du if 180 <= d <= 240); lg = sum(1 for d in du if d > 240)
        dur = f'Duration of training: {sh} of {len(du)} sessions under 3 hours, {mid} between 3 and 4 hours, {lg} above 4 hours.'
    else:
        dur = 'Duration of training was not recorded in the AIC/UCMO monitoring for this campaign.'
    callout(sl, 0.45, 5.75, 12.45, 0.7, [[(dur, {'size': 12})]], 'Duration of training', 'gold', size=12)
    note = f'Source: AIC/UCMO training monitoring, {where}, {cs}.' + ('' if c == latest else f' {latest.replace(" 2026", "")} AIC/UCMO trainings were not monitored; {cs} is the latest campaign in this comparison with monitoring data.')
    text(sl, 0.45, 6.62, 12.4, 0.3, note, 10, False, 'muted', italic=True)
    return sl
