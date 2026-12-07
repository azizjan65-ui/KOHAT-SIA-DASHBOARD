"""MPQA HTML-as-xls export -> DATA.mpq rows. Validated against SNID Nov rows in the dashboard."""
import pandas as pd, io, re
def num(v):
    try:
        f = float(str(v).replace('%', '').strip()); return None if f != f else round(f, 2)
    except Exception: return None
def rows(path, r):
    t = pd.read_html(io.StringIO(open(path, encoding='utf-8', errors='ignore').read()), header=None)[0]
    out = []
    for _, x in t.iterrows():
        d = str(x[1]).strip().upper()
        if d not in ('HANGU', 'KARAK', 'KOHAT', 'KURRAM', 'ORAKZAI'): continue
        u = str(x[3]).strip(); tn = str(x[2]).strip().upper()
        k = d + '|' + re.sub(r'[^A-Z0-9]', '', u.upper())
        out.append({'r': r, 'k': k, 'd': d, 't': tn, 'u': u.title() if u.isupper() else u, 'mp': num(x[8]), 'ds': num(x[6]), 'fv': num(x[7]), 'rp': str(x[5]).strip(), 's': [num(x[j]) for j in range(9, 26)]})
    return out
