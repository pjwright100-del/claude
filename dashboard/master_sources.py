"""Combine every deliverables/Prospect_Attendance_Sources_<Country>.xlsx into Prospect_Attendance_Sources_All.xlsx (one tab).

python3 master_sources.py [DELIVERABLES_DIR]
"""
import collections, glob, os, sys
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

DIR = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'deliverables')
OUT = os.path.join(DIR, 'Prospect_Attendance_Sources_All.xlsx')
NAMES = {'UK': 'United Kingdom', 'US': 'United States'}
rows = []
for f in sorted(glob.glob(os.path.join(DIR, 'Prospect_Attendance_Sources_*.xlsx'))):
    tag = os.path.basename(f)[len('Prospect_Attendance_Sources_'):-5]
    if tag == 'All': continue
    ws = load_workbook(f)['Attendance sources']
    h = [c.value for c in ws[1]]; ix = {k: i for i, k in enumerate(h)}
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not any(r): continue
        g = lambda k: r[ix[k]] if k in ix else None
        rows.append([NAMES.get(tag, tag), g('Market'), g('Organization'), g('City'), g('State') or '', g('Website'), g('Annual attendance'), g('Band'),
                     g('Year'), g('Source'), g('Source URL'), g('Confidence'), g('Note')])
rows.sort(key=lambda r: (r[0], str(r[1]), -(r[6] or -1), str(r[2])))
wb = Workbook(); ws = wb.active; ws.title = 'All sources'
H = ['Country', 'Market', 'Organization', 'City', 'State', 'Website', 'Annual attendance', 'Band', 'Year', 'Source', 'Source URL', 'Confidence', 'Note']
W = [15, 18, 44, 18, 7, 34, 16, 11, 9, 44, 50, 11, 50]
for j, (t, w) in enumerate(zip(H, W), 1):
    c = ws.cell(row=1, column=j, value=t); c.font = Font(name='Arial', bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='0D0D0D')
    ws.column_dimensions[get_column_letter(j)].width = w
for i, r in enumerate(rows, 2):
    for j, v in enumerate(r, 1):
        c = ws.cell(row=i, column=j, value=v); c.font = Font(name='Arial')
        if j == 7 and v: c.number_format = '#,##0'
        if j == 11 and v and str(v).startswith('http'): c.hyperlink = v; c.font = Font(name='Arial', color='4361F3', underline='single')
ws.freeze_panes = 'D2'; ws.auto_filter.ref = f"A1:{get_column_letter(len(H))}{len(rows) + 1}"
by = collections.OrderedDict()
for r in rows:
    b = by.setdefault(r[0], [0, 0, collections.Counter()]); b[0] += 1
    if r[6]: b[1] += 1; b[2][r[11] or 'unrated'] += 1
a = wb.create_sheet('About')
lines = ['Prospect attendance sources: all countries',
         'One row per prospect on the Metro Market Snapshot dashboard, from the per-country research passes (December 2026, Claude research agents). Filter by Country or Market.',
         'Rules given to researchers: record only a figure a source explicitly states for that organization; never estimate. Prefer 2022 onward; older figures are kept when they are the latest published (see Year).',
         'Confidence: high = official or primary source; medium = reputable secondary source; low = indirect, dated or undated source, or a figure carried over without a recorded source.',
         'Rows with no attendance: no published figure was found.', '']
for t in lines: a.append([t])
a.append(['Country', 'Prospects', 'With attendance', 'High', 'Medium', 'Low'])
for k, (n, w, cc) in by.items(): a.append([k, n, w, cc['high'], cc['medium'], cc['low']])
a.append(['Total', sum(v[0] for v in by.values()), sum(v[1] for v in by.values()),
          sum(v[2]['high'] for v in by.values()), sum(v[2]['medium'] for v in by.values()), sum(v[2]['low'] for v in by.values())])
for row in a.iter_rows():
    for c in row: c.font = Font(name='Arial')
a['A1'].font = Font(name='Arial', bold=True, size=13)
for c in a[len(lines) + 1]: c.font = Font(name='Arial', bold=True)
for c in a[a.max_row]: c.font = Font(name='Arial', bold=True)
a.column_dimensions['A'].width = 18
for col in 'BCDEF': a.column_dimensions[col].width = 15
wb.save(OUT); print('saved', OUT, len(rows), 'rows')
