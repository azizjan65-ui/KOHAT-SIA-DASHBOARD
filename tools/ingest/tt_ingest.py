"""Team Training Monitoring CSV (ODK export) -> DATA.tt rows (district + tehsil level).
Mapping validated against the SNID Nov rows already in the dashboard."""
import csv, collections
KOH = ['HANGU', 'KARAK', 'KOHAT', 'KURRAM', 'ORAKZAI']
IND = {'venue': 't_venue', 'agenda': 'tmat_agenda', 'tally': 'tmar_tsheet', 'vials': 'tmar_vaccvial', 'rmap': 'tmar_rmap', 'fm': 'tmar_fm', 'chalk': 'tmar_chalk', 'other': 'tmar_other', 'brief': 'brief_guidline',
       'aic': 'aic_sit', 'video': 'vacc_admin_videos', 'method': 'stall_method', 's_ipc': 'sk_ipc', 's_vacc': 'sk_vacc_administration', 's_fm': 'sk_finger_mark', 's_door': 'sk_door_marking', 's_data': 'sk_data_record', 's_gen': 'sk_gender',
       'o_ipc': 'sop_ipc', 'o_vacc': 'sop_vacc_administration', 'o_fm': 'sop_finger_mark', 'o_door': 'sop_door_marking', 'o_data': 'sop_data_record', 'o_gen': 'sop_gender', 'qa': 'qa', 'water': 'water_avail', 'wash': 'func_wash'}
I = lambda v: int(float(v)) if v not in ('', None) else 0
def agg(z, r, D, T, ind=IND, dub=(150, 190)):
    i = {}
    for k, c in ind.items():
        v = [x.get(c) for x in z if x.get(c) in ('0', '1', '2')]
        i[k] = round(100 * sum(1 for a in v if a == '1') / len(v), 2) if v else None
    du = [0, 0, 0]
    for x in z:
        m = I(x['duration']); du[0 if m < dub[0] else (1 if m < dub[1] else 2)] += 1
    return {'r': r, 'D': D, 'T': T, 'src': 'raw', 's': len(z), 'uc': len({u for x in z for u in x['ucs'].split(',') if u.strip()}) if False else len({x['ucs'] for x in z}), 'exp': sum(I(x['no_partcpnt']) for x in z), 'pa': sum(I(x['attend_m']) for x in z), 'fe': sum(I(x['attend_f']) for x in z), 'nw': sum(I(x['new_partcpnt']) for x in z), 'du': du, 'i': i}
def rows(path, r):
    z = [x for x in csv.DictReader(open(path, encoding='utf-8-sig')) if x['district_name'] in KOH and x.get('is_archive', '0') in ('0', '')]
    for x in z: x['tehsil_name'] = x['tehsil_name'].upper().strip()
    out = [agg(z, r, 'DIVISION', None)]
    for D in KOH:
        zd = [x for x in z if x['district_name'] == D]
        if not zd: continue
        out.append(agg(zd, r, D, None))
        for T in sorted({x['tehsil_name'] for x in zd}): out.append(agg([x for x in zd if x['tehsil_name'] == T], r, D, T))
    return out
