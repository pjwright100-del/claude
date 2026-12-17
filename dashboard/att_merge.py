"""Merge one attendance research pass into the dashboard data and write the country's sources sheet.

python3 att_merge.py DATA_JSON RESEARCH_DIR COUNTRY OUT_XLSX "Typical sources text"

RESEARCH_DIR holds items.json (id, market, name, city, website, had) and out_*.json
(id, attendance, year, source, source_url, confidence, note) from the research agents.
Rows already in OUT_XLSX for other markets are kept.
"""
import glob, json, os, re, sys
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

H = ['Market', 'Organization', 'City', 'Country', 'Website', 'Annual attendance', 'Band', 'Year', 'Source', 'Source URL', 'Confidence', 'Note']
W = [24, 44, 18, 7, 34, 16, 11, 8, 44, 50, 11, 60]
BLUE = '1F5FAE'
LIMS = [1e3, 5e3, 1e4, 2.5e4, 5e4, 1e5, 5e5, 1e6, 5e6]
NAMES = ["0-1K", "1K-5K", "5K-10K", "10K-25K", "25K-50K", "50K-100K", "100K-500K", "500K-1M", "1M-5M", "5M+"]
NR = re.compile(r'not researched|budget exhausted', re.I)

def band(n):
    for lim, nm in zip(LIMS, NAMES):
        if n < lim: return nm
    return NAMES[-1]

def num(v):
    try: return int(float(v)) if v not in (None, '', 'null') else None
    except (TypeError, ValueError): return None

def write_sheet(rows, markets, out_xlsx, country, sources, intro):
    """Write the country sheet; rows already in out_xlsx for other markets are kept."""
    if os.path.exists(out_xlsx):
        for r in load_workbook(out_xlsx)['Attendance sources'].iter_rows(min_row=2, values_only=True):
            if r[0] not in markets: rows.append(list(r))
    rows.sort(key=lambda r: (r[0], -(r[5] or -1), r[1]))
    wb = Workbook(); ws = wb.active; ws.title = 'Attendance sources'
    for j, (h, w) in enumerate(zip(H, W), 1):
        c = ws.cell(row=1, column=j, value=h); c.font = Font(name='Arial', bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor=BLUE)
        ws.column_dimensions[get_column_letter(j)].width = w
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            c = ws.cell(row=i, column=j, value=v); c.font = Font(name='Arial')
            if j == 6 and v: c.number_format = '#,##0'
            if j == 10 and v: c.hyperlink = v; c.font = Font(name='Arial', color=BLUE, underline='single')
    ws.freeze_panes = 'C2'; ws.auto_filter.ref = f"A1:L{len(rows) + 1}"
    a = wb.create_sheet('About')
    lines = [f'Prospect attendance sources: {country} prospects',
             intro,
             'Rules given to the researchers: record only a figure a source explicitly states for that organization; never estimate. Prefer figures from 2022 onward; older figures are kept when they are the latest published (see Year).',
             f'Typical sources: {sources}',
             'Confidence: high = official or primary source; medium = reputable secondary source; low = indirect or dated source, or a figure carried over from earlier research without a recorded source.',
             'Band: the same attendance bands used in Salesforce and on the dashboard.',
             'Source = "No published figure found": researched, but no figure is published.']
    for i, t in enumerate(lines, 1):
        c = a.cell(row=i, column=1, value=t); c.font = Font(name='Arial', bold=(i == 1), size=13 if i == 1 else 11); c.alignment = Alignment(wrap_text=True, vertical='top')
    a.column_dimensions['A'].width = 120
    wb.save(out_xlsx)
    return len(rows)

def main(data_path, rdir, country, out_xlsx, sources):
    d = json.load(open(data_path, encoding='utf-8'))
    P = {k: i for i, k in enumerate(d['pf'])}
    items = {it['id']: it for it in json.load(open(os.path.join(rdir, 'items.json'), encoding='utf-8'))}
    res = {}
    for f in sorted(glob.glob(os.path.join(rdir, 'out_*.json'))):
        for r in json.load(open(f, encoding='utf-8')):
            i = int(r['id'])
            if i in res and num(res[i].get('attendance')) and not num(r.get('attendance')): continue
            res[i] = r
    missing = [i for i in items if i not in res]
    if missing: sys.exit(f'missing research results for ids {missing}')
    rows, markets, stats = [], set(), {'with': 0, 'without': 0, 'kept_old': 0}
    for i, it in items.items():
        r = res[i]; markets.add(it['market'].split('|')[0])
        att = num(r.get('attendance'))
        src, url, yr, conf, note = r.get('source', ''), r.get('source_url', ''), str(r.get('year') or ''), r.get('confidence', ''), r.get('note', '')
        if att is None and it.get('had'):
            att, src, url, yr, conf, note = num(it['had']), 'Earlier prospect research; source not recorded', '', '', 'low', 'Not re-confirmed in the attendance pass.'
            stats['kept_old'] += 1
        hit = [row for row in d['prospects'][it['market']] if row[P['n']] == it['name']]
        if len(hit) != 1: sys.exit(f"prospect not found once: {it['name']}")
        hit[0][P['vis']] = att or ''
        hit[0][P['vs']] = (f"{yr + ' · ' if yr else ''}{src}" if att else '')
        stats['with' if att else 'without'] += 1
        pending = att is None and bool(NR.search(note or ''))
        rows.append([it['market'].split('|')[0], it['name'], it['city'], country, it['website'], att, band(att) if att else '', yr if att else '',
                     src if att else ('Not yet researched' if pending else 'No published figure found'), url if att else '', conf if att else '', note])
    json.dump(d, open(data_path, 'w', encoding='utf-8'), ensure_ascii=False)
    n = write_sheet(rows, markets, out_xlsx, country, sources,
                    f'Research pass: December 2026, web research by Claude research agents, one row per {country} prospect on the Metro Market Snapshot dashboard.')
    print(stats, '| sheet rows', n)

if __name__ == '__main__':
    if len(sys.argv) != 6: sys.exit(__doc__)
    main(*sys.argv[1:])
