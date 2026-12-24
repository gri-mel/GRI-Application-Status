"""Builds the Needs Assessment (NA) data shown in the CSO directory pop-out and encrypts it.
Reads the two MEL analysis workbooks:
  --xlsx14  "CSOs Stage Analysis - NA Cohort 1 to Cohort 4.xlsx"  (sheets for Cohort 1, 2, 3 and 4)
  --xlsx5   "CSOs Stage Analysis - NA Cohort 5.xlsx"
Output keeps only: CSO code, cohort, theme scores per cycle and the overall average per cycle. No organisation names are written.
Usage: python3 internal/build_na.py --xlsx14 a.xlsx --xlsx5 b.xlsx --out internal/na.enc.json [--pass-env INTERNAL_PASS]
Only counts are printed."""
import sys, os, json, argparse, datetime, re, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from build_internal import enc_obj

ap = argparse.ArgumentParser()
ap.add_argument('--xlsx14', required=True); ap.add_argument('--xlsx5', required=True)
ap.add_argument('--out'); ap.add_argument('--pass-env', default='INTERNAL_PASS'); ap.add_argument('--json-out')
a = ap.parse_args()
pw = os.environ.get(a.pass_env, '')
warn = collections.Counter()

THEMES = ['Governance', 'Staff and Culture', 'Finance', 'Policies', 'Control System', 'Legal Compliances', 'Program Systems', 'MEL', 'Fundraising', 'Communication']
def theme_of(h):
    s = h.lower()
    if s.startswith('governance'): return 0
    if 'staff' in s and 'culture' in s: return 1
    if s.startswith('finance'): return 2
    if 'polic' in s: return 3
    if s.startswith('control'): return 4
    if s.startswith('legal'): return 5
    if s.startswith('program'): return 6
    if s.startswith('mel'): return 7
    if s.startswith('fundraising'): return 8
    if s.startswith('communication'): return 9
    return None
# cycle token -> (cohort number) labels, in order
CYC = {
    1: [('Phase-1', 'Baseline', 'Phase 1'), ('Phase-2', 'Endline', 'Phase 2')],
    2: [('Phase-1', 'Baseline', 'Phase 1'), ('Phase-2', 'Endline', 'Phase 2')],
    3: [('2024', 'Baseline', '2024'), ('2025', 'Mid 1', '2025'), ('2026', 'Mid 2', '2026')],
    4: [('2025', 'Baseline', '2025'), ('2026', 'Mid 1', '2026')],
    5: [('2026', 'Baseline', '2026')],
}
def band(x):
    return None if x is None else ('Emerging' if x <= 2.0 else ('Evolving' if x <= 3.0 else 'Established'))  # cut-offs used in the MEL analysis files (all cohorts)
def num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None

OUT = {}; diff = collections.Counter()
def read_sheet(ws, cohort):
    rows = list(ws.iter_rows(values_only=True))
    hdr = [re.sub(r'\s+', ' ', str(x or '')).strip() for x in rows[0]]
    cyc = CYC[cohort]
    idcol = next((i for i, h in enumerate(hdr) if h.lower() in ('id-code', 'id')), None)
    if idcol is None: raise SystemExit('No ID column in sheet "%s"' % ws.title)
    sc = {}; stg = {}; avg = {}
    for i, h in enumerate(hdr):
        t = theme_of(h)
        for ci, (tok, _, _) in enumerate(cyc):
            if t is not None and re.search(r'[-_ ]' + re.escape(tok) + r'$', h):
                (stg if 'stage' in h.lower() else sc)[(t, ci)] = i
            if h.lower().startswith('csos avg') and h.endswith(tok): avg[ci] = i
            if h.lower().startswith('csos stage') and h.endswith(tok): stg[('o', ci)] = i
    miss = [(THEMES[t], c) for t in range(10) for c in range(len(cyc)) if (t, c) not in sc]
    if miss: raise SystemExit('Missing theme/cycle columns in sheet "%s": %s' % (ws.title, ', '.join('%s %s' % (m[0], cyc[m[1]][0]) for m in miss[:6])))
    n = 0
    for r in rows[1:]:
        code = str(r[idcol] or '').strip()
        if not re.match(r'^C\d{4}$', code): continue
        th = [[num(r[sc[(t, c)]]) for c in range(len(cyc))] for t in range(10)]
        ov = []
        for c in range(len(cyc)):
            v = num(r[avg[c]]) if c in avg else None
            if v is None:
                vals = [th[t][c] for t in range(10) if th[t][c] is not None]
                v = sum(vals) / len(vals) if len(vals) == 10 else None
                if v is not None: diff['overall computed from themes'] += 1
            ov.append(v)
        for t in range(10):
            for c in range(len(cyc)):
                f = r[stg[(t, c)]] if (t, c) in stg else None
                if f and th[t][c] is not None and str(f).strip() != band(th[t][c]): diff['band differs from file stage'] += 1
        if code in OUT: warn['duplicate CSO codes'] += 1
        OUT[code] = {'c': cohort, 'cy': [[l, y] for _, l, y in cyc], 's': [[None if v is None else round(v, 2) for v in row] for row in th], 'o': [None if v is None else round(v, 2) for v in ov]}
        n += 1
    return n

wb = openpyxl.load_workbook(a.xlsx14, read_only=True, data_only=True)
want = {1: r'^c-?1[ _]', 2: r'^c-?2[ _]', 3: r'^c-?3[ -]', 4: r'^c-?4[ _]'}
cnt = {}
for k, pat in want.items():
    ws = next((w for w in wb.worksheets if re.search(pat, w.title.lower()) and 'to' not in w.title.lower()), None)
    if ws is None: raise SystemExit('Sheet for Cohort %d not found in the Cohort 1 to 4 file' % k)
    cnt[k] = read_sheet(ws, k)
wb5 = openpyxl.load_workbook(a.xlsx5, read_only=True, data_only=True)
cnt[5] = read_sheet(wb5.worksheets[0], 5)
D = {'updated': datetime.datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC'), 'themes': THEMES, 'cso': OUT}
print('NA CSOs per cohort:', ', '.join('C%d %d' % (k, v) for k, v in sorted(cnt.items())), '| total', len(OUT))
for k, v in sorted(diff.items()): print('NOTE', k + ':', v)
for k, v in sorted(warn.items()): print('NOTE', k + ':', v)
if a.json_out: json.dump(D, open(a.json_out, 'w'), ensure_ascii=False)
if a.out:
    if not pw: raise SystemExit('Passphrase env var not set: ' + a.pass_env)
    json.dump(enc_obj(D, pw), open(a.out, 'w'))
