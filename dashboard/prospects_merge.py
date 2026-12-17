"""Add a newly built prospect list (with attendance) to the dashboard data and the country's sources sheet.

python3 prospects_merge.py DATA_JSON LIST_JSON COUNTRY OUT_XLSX "Typical sources text" [shared.domain ...]

LIST_JSON: {"key": "City||CC", "notes": "...", "prospects": [{name, website, description, legal_structure, type,
primary_focus, address, city, status, attendance, attendance_year, attendance_source, attendance_source_url,
attendance_confidence, attendance_note?}]}
Prospects matching a CRM org in that market (by name or website domain) or an existing prospect are dropped.
Extra arguments are shared domains (e.g. a city portal) that must not count as a match.
"""
import json, os, re, sys, unicodedata
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from att_merge import band, num, write_sheet

def norm(s):
    s = unicodedata.normalize('NFKD', s or '').encode('ascii', 'ignore').decode().lower()
    return re.sub(r'[^a-z0-9]+', ' ', s).strip()

def dom(u):
    u = re.sub(r'^https?://', '', (u or '').strip().lower())
    return re.sub(r'^www\.', '', u.split('/')[0])

def main(data_path, list_path, country, out_xlsx, sources, *shared):
    d = json.load(open(data_path, encoding='utf-8')); P = {k: i for i, k in enumerate(d['pf'])}; F = d['f']
    m = json.load(open(list_path, encoding='utf-8')); key = m['key']
    crm = [r for r in d['rows'] if r[F.index('m')] == key]
    crm_n = {norm(r[0]) for r in crm}; crm_d = {dom(r[F.index('w')]) for r in crm} - {''} - set(shared)
    lst = d['prospects'].setdefault(key, [])
    seen_n = {norm(o[P['n']]) for o in lst}; seen_d = {dom(o[P['w']]) for o in lst} - {''} - set(shared)
    rows, dropped = [], []
    for p in m['prospects']:
        nn, dd = norm(p['name']), dom(p.get('website'))
        if nn in crm_n or nn in seen_n or (dd and dd not in shared and (dd in crm_d or dd in seen_d)):
            dropped.append(p['name']); continue
        seen_n.add(nn); seen_d.add(dd)
        att = num(p.get('attendance')); yr = str(p.get('attendance_year') or ''); src = p.get('attendance_source') or ''
        row = [''] * len(d['pf'])
        vals = dict(n=p['name'], w=p.get('website', ''), d=p.get('description', ''), vis=att or '', ls=p.get('legal_structure', 'Unknown'),
                    ty=p.get('type', 'Other'), fo=p.get('primary_focus', ''), dg='', a=p.get('address', ''), c=p.get('city', ''),
                    s=p.get('status', 'Prospect'), ln='', vs=(f"{yr + ' · ' if yr else ''}{src}" if att else ''))
        for k, v in vals.items(): row[P[k]] = v
        lst.append(row)
        rows.append([key.split('|')[0], p['name'], p.get('city', ''), country, p.get('website', ''), att, band(att) if att else '', yr if att else '',
                     src if att else 'No published figure found', p.get('attendance_source_url', '') if att else '',
                     p.get('attendance_confidence', '') if att else '', p.get('attendance_note', '')])
    if m.get('notes'): d.setdefault('pnotes', {})[key] = m['notes'].strip()[:600]
    if not crm and key not in d.get('pmarkets', {}):
        sys.exit(f'{key} has no CRM orgs: add a pmarkets entry (label, cc, rg) first')
    json.dump(d, open(data_path, 'w', encoding='utf-8'), ensure_ascii=False)
    added, with_att = len(rows), sum(1 for r in rows if r[5])
    n = write_sheet(rows, set(), out_xlsx, country, sources,
                    f'December 2026: prospect lists built and researched for attendance by Claude research agents, one row per {country} prospect on the Metro Market Snapshot dashboard.')
    print(key, 'added', added, 'with attendance', with_att, '| dropped', dropped, '| sheet rows', n)

if __name__ == '__main__':
    if len(sys.argv) < 6: sys.exit(__doc__)
    main(*sys.argv[1:])
