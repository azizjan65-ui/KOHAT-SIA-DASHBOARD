"""Aggregate the PTP daily-record files (one tab-separated .xls per district) into DATA.ptp in index.html.
usage: build_ptp.py <folder with the 5 PTP files> [index.html]"""
import sys, glob, json, os
import pandas as pd
src = sys.argv[1]; idx = sys.argv[2] if len(sys.argv) > 2 else os.path.join(os.path.dirname(__file__), '..', '..', 'index.html')
d = pd.concat([pd.read_csv(f, sep='\t', dtype=str, low_memory=False, encoding='latin1') for f in sorted(glob.glob(os.path.join(src, '*.xls')))])
num = ['Coverage','ExpChildrenDay','ZeroDose','no_of_refusals','new_born_vaccination','CB_InUpto10','OPVGiven','OPVUsed','OPVReturned','NoOfTeams']
for c in num: d[c] = pd.to_numeric(d[c], errors='coerce').fillna(0).clip(lower=0)  # a few entries are negative typing errors, counted as 0
d['dt'] = pd.to_datetime(d.VaccinationDate, errors='coerce')
d = d[d.dt.notna() & (d.dt.dt.year >= 2016)].copy()
# a record re-submitted with identical values (ID and time stamp differ) is counted once; same site and day with different values (two shifts) are both kept
d = d.drop_duplicates([c for c in d.columns if c not in ('ID', 'TimeStamp', 'Unnamed: 41')])
d['y'] = d.dt.dt.year; d['m'] = d.dt.dt.month
g = d.groupby(['y', 'm', 'District'])
ym = []
for (y, m, di), x in g:
    ym.append([int(y), int(m), di, len(x), int(x.Site_ID.nunique()), int(x.Coverage.sum()), int(x.ExpChildrenDay.sum()), int(x.ZeroDose.sum()), int(x.no_of_refusals.sum()), int(x.new_born_vaccination.sum()), int(x.OPVGiven.sum()), int(x.OPVUsed.sum()), int(x.OPVReturned.sum())])
posts = []
x = d[d.y >= 2025]
for (y, di, sid), p in x.groupby(['y', 'District', 'Site_ID']):
    r = p.iloc[-1]
    posts.append([int(y), di, r.Tehsil, r.UC, r.PostName, r.PostType, r.PostLocation, r.PostDuration, r.SecurityRisk, r.PostStatus, len(p), int(p.Coverage.sum()), int(p.ExpChildrenDay.sum()), int(p.ZeroDose.sum()), int(p.no_of_refusals.sum()), int(p.new_born_vaccination.sum()), int(p.OPVUsed.sum()), int(p.OPVReturned.sum()), p.dt.min().strftime('%Y-%m-%d'), p.dt.max().strftime('%Y-%m-%d')])
dd = d[d.y >= 2025].assign(ds=lambda z: z.dt.dt.strftime('%Y-%m-%d'))
sites = []; sidx = {}
for sid, p in dd.groupby('Site_ID'):
    r = p.sort_values('dt').iloc[-1]; sidx[sid] = len(sites); sites.append([r.District, r.PostName, r.PostType, r.Tehsil])
days = []
for (dt, sid), p in dd.groupby(['ds', 'Site_ID']):
    days.append([dt, sidx[sid], int(p.Coverage.sum()), int(p.ExpChildrenDay.sum()), int(p.ZeroDose.sum()), int(p.no_of_refusals.sum()), int(p.new_born_vaccination.sum()), int(p.OPVUsed.sum()), int(p.OPVReturned.sum())])
ptp = {'ym': ym, 'posts': posts, 'sites': sites, 'day': days, 'upto': d.dt.max().strftime('%Y-%m-%d')}
raw = open(idx).read(); i = raw.index('const DATA=') + 11
D, end = json.JSONDecoder().raw_decode(raw[i:])
D['ptp'] = ptp
open(idx, 'w').write(raw[:i] + json.dumps(D, separators=(',', ':'), ensure_ascii=False) + raw[i + end:])
print('day rows', len(days), 'ym rows', len(ym), 'posts', len(posts), 'upto', ptp['upto'])
