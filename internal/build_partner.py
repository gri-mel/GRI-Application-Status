"""Builds the Partner Support data (1:1 partner support, helpline calls, monthly group calls) from 'Partner Support Tracker.xlsx'
and encrypts it. Caller names, phone numbers, call notes, query/resolution text and session remarks are NEVER read into the output.
Usage: python3 internal/build_partner.py --xlsx <file> --out internal/partner.enc.json [--directory internal/directory.enc.json] [--lms internal/lms.enc.json]
                                          [--pass-env INTERNAL_PASS] [--json-out partner.json]
Only counts are printed (no names)."""
import sys, os, json, argparse, datetime, re, difflib, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from build_internal import enc_obj, dec

ap = argparse.ArgumentParser()
ap.add_argument('--xlsx', required=True); ap.add_argument('--out'); ap.add_argument('--pass-env', default='INTERNAL_PASS')
ap.add_argument('--directory'); ap.add_argument('--lms'); ap.add_argument('--aliases'); ap.add_argument('--json-out')
a = ap.parse_args()
pw = os.environ.get(a.pass_env, '')
warn = collections.Counter()

def txt(v): return ' '.join(str(v).replace('\xa0', ' ').split()) if v is not None else ''
def num(v):
    try: return float(v)
    except Exception: return None
def d_iso(v):
    if v is None or v == '': return None
    if isinstance(v, datetime.datetime): return v.date().isoformat()
    if isinstance(v, datetime.date): return v.isoformat()
    s = txt(v)
    if re.match(r'^\d{4}-\d{2}-\d{2}', s): return s[:10]
    m = re.match(r'^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$', s)
    if m:
        x, y, z = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try: return datetime.date(z, x, y).isoformat() if x <= 12 else datetime.date(z, y, x).isoformat()
        except Exception: pass
    return None
def hour(v):
    if isinstance(v, (datetime.time, datetime.datetime)): return v.hour
    m = re.match(r'^(\d{1,2}):\d{2}', txt(v)); return int(m.group(1)) if m else None

wb = openpyxl.load_workbook(a.xlsx, data_only=True)
def sheet(key):
    for ws in wb.worksheets:
        if key in ws.title.lower(): return ws
    raise SystemExit('Sheet not found: ' + key)
def table(ws, need):
    hdr = {txt(c.value).lower().rstrip(): i for i, c in enumerate(ws[1]) if txt(c.value)}
    miss = [n for n in need if n.lower() not in hdr]
    if miss: raise SystemExit('Missing column(s) in sheet "%s": %s' % (ws.title, ', '.join(miss)))
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not any(v is not None and txt(v) != '' for v in r): continue
        rows.append(lambda n, r=r: r[hdr[n.lower()]] if n.lower() in hdr and hdr[n.lower()] < len(r) else None)
    return rows

# ---------- directories used to match organisations ----------
def norm(s):
    s = str(s).lower().replace('&', ' and '); s = re.sub(r'[^a-z0-9 ]', ' ', s); return ' '.join(s.split())
STOP = set('the of and for ngo trust society samiti sansthan sanstha foundation organisation organization welfare development rural vikas seva mandal sangathan kendra india social education educational research centre center institute association committee group youth women mahila sewa samaj sanstan sangh parishad'.split())
def toks(s): return {t for t in norm(s).split() if t not in STOP and len(t) > 1}
POOL = []   # {code,name,cohort,state,district,kind}
if a.directory and os.path.exists(a.directory) and pw:
    try:
        for d in dec(json.load(open(a.directory, encoding='utf8')), pw)['cso']:
            POOL.append({'code': d.get('code'), 'name': d.get('name', ''), 'cohort': d.get('cohort') or 'Cohort', 'state': d.get('state') or '', 'district': d.get('district') or '', 'kind': 'cohort'})
    except Exception: warn['directory not readable'] += 1
nb = 0
if a.lms and os.path.exists(a.lms) and pw:
    try:
        for o in dec(json.load(open(a.lms, encoding='utf8')), pw)['orgs']:
            if re.match(r'^need', (o.get('co') or '').strip(), re.I):
                POOL.append({'code': None, 'name': o.get('n', ''), 'cohort': 'Need based', 'state': o.get('st') or '', 'district': '', 'kind': 'need'}); nb += 1
    except Exception: warn['LMS list not readable'] += 1
PN = [(norm(p['name']), toks(p['name']), p) for p in POOL]
_cache = {}
UNM = set(); MC = collections.Counter()
ALI = {}; IGN = set()
if a.aliases and os.path.exists(a.aliases):
    try:
        _j = json.load(open(a.aliases, encoding='utf8')); ALI = {norm(k): norm(v) for k, v in _j.get('match', {}).items()}; IGN = {norm(x) for x in _j.get('ignore', [])}
    except Exception: warn['alias file not readable'] += 1
BYN = {}
for pn, pt, p in PN: BYN.setdefault(pn, p)
def match(org):
    # accuracy first: confirmed alias list, else exact name (after tidying); no guessing
    n = norm(org)
    if not n or n in IGN: return None
    if n in ALI: return BYN.get(ALI[n])
    return BYN.get(n)

STATE_FIX = {'maharasthra': 'Maharashtra', 'gujrat': 'Gujarat', 'chattisgarh': 'Chhattisgarh', 'orissa': 'Odisha', 'jharkhand ': 'Jharkhand', 'new delhi': 'Delhi'}
def state(v):
    s = txt(v)
    if not s or s.lower() in ('not applicable', 'na', 'n/a'): return ''
    s = STATE_FIX.get(s.lower(), s); return s.title() if s.islower() or s.isupper() else s
def cohort_label(v):
    s = txt(v).lower()
    if not s: return ''
    if s.startswith('need'): return 'Need based'
    m = re.match(r'^cohort\s*(\d+)$', s); return 'Cohort ' + m.group(1) if m else txt(v)
SVC_ALLOWED = ['Program', 'Communication', 'Finance', 'Fundraising', 'MEL', 'Strategy', 'All']
def svc(v):
    s = txt(v)
    for k in SVC_ALLOWED:
        if s.lower() == k.lower(): return k
    if s.lower() == 'policy and finance': return 'Policy and Finance'
    warn['unrecognised team values'] += 1 if s else 0
    return s or 'Not set'
def medium(v):
    s = txt(v).lower()
    if not s: return 'Not set'
    if s == 'meeting/mobile calls': return 'Meeting or phone (not specified)'
    if s in ('meeting', 'in-person meeting', 'in person meeting'): return 'Meeting'
    if s.startswith('mobile') or 'whatsapp' in s or s == 'call': return 'Phone or WhatsApp'
    if s == 'email': return 'Email'
    if s == 'field visit': return 'Field visit'
    warn['unrecognised medium values'] += 1; return txt(v)
def status(v):
    s = txt(v).lower()
    if not s: return 'Not set'
    if s.startswith('clos'): return 'Closed'
    if s.replace('-', '').startswith('ongoing'): return 'Ongoing'
    if s.startswith('open'): return 'Open'
    warn['unrecognised status values'] += 1; return txt(v)
yn = lambda v: 'Yes' if txt(v).lower().startswith('y') else ('No' if txt(v).lower() in ('no', 'n') else '')

# ---------- 1 on 1 partner support ----------
O = []
for r in table(sheet('1 on 1'), ['Org Name', 'Cohort/Need Based', 'Medium of Engagement', 'Type of Support/Input', 'Service', 'Resource Name', 'Date', 'Duration of Support (min)', 'Status']):
    org = txt(r('Org Name')); mi = num(r('Duration of Support (min)'))
    if not org: warn['1:1 rows without organisation'] += 1; continue
    if mi is None: warn['1:1 rows without minutes'] += 1; mi = 0
    m = match(org); MC['o2o'] += 1 if m else 0
    if not m: UNM.add(norm(org))
    lab = cohort_label(r('Cohort/Need Based'))
    d = d_iso(r('Date')); warn['1:1 rows without a readable date'] += 0 if d else 1
    row = {'d': d, 'org': m['name'] if m else org, 'coh': lab or 'Not set', 'svc': svc(r('Service')), 'who': txt(r('Resource Name')) or 'Not set', 'med': medium(r('Medium of Engagement')),
           'typ': txt(r('Type of Support/Input')) or 'Not set', 'min': int(round(mi)), 'st': status(r('Status')),
           'code': m['code'] if m else None, 'state': m['state'] if m else '', 'dist': m['district'] if m else ''}
    if not lab and m: row['coh'] = m['cohort']; warn['1:1 cohort filled from lists'] += 1
    elif lab and m and m['kind'] == 'cohort' and m['cohort'] != lab: warn['1:1 label differs from CSO directory'] += 1
    O.append(row)

# ---------- helpline ----------
H = []
need = ['Call Category', 'Call Sub-Category', 'Org. Name', 'District', 'State', 'Month', 'Date', 'Time', 'Name of Call Handler', 'Category (Vertical)', 'Sub-Category',
        'Escalated to SME (Yes/No)', 'Date of Escalation to SME', 'SME Name', 'SME Response Date', 'Further Support Required (Yes/No)', 'Query Status (Open/Closed)', 'Closed Date']
for r in table(sheet('helpline'), need):
    dt = d_iso(r('Date')); mo = d_iso(r('Month')) or dt
    if not mo: warn['helpline rows without a readable month'] += 1; continue
    org = txt(r('Org. Name')); m = match(org) if org else None; MC['hel'] += 1 if m else 0
    if org and not m: UNM.add(norm(org))
    e, s_ = d_iso(r('Date of Escalation to SME')), d_iso(r('SME Response Date')); days = None
    if e and s_:
        dd = (datetime.date.fromisoformat(s_) - datetime.date.fromisoformat(e)).days
        if 0 <= dd <= 60: days = dd
        else: warn['helpline escalation dates that do not add up'] += 1
    cc = txt(r('Call Category')).lower(); cs = txt(r('Call Sub-Category'))
    st_ = state(r('State')) or (m['state'] if m else '')
    H.append({'d': dt, 'mon': mo[:7], 'cat': 'Incoming' if cc.startswith('inc') else ('Outgoing' if cc.startswith('out') else 'Other'), 'sub': cs or 'Not set',
              'org': m['name'] if m else org, 'state': st_, 'dist': txt(r('District')) or (m['district'] if m else ''), 'who': txt(r('Name of Call Handler')) or 'Not set',
              'vert': txt(r('Category (Vertical)')) or 'Not set', 'topic': txt(r('Sub-Category')) or 'Not set',
              'esc': yn(r('Escalated to SME (Yes/No)')), 'sme': txt(r('SME Name')) if txt(r('SME Name')).lower() != 'not applicable' else '', 'days': days,
              'more': yn(r('Further Support Required (Yes/No)')), 'status': status(r('Query Status (Open/Closed)')), 'hr': hour(r('Time')),
              'coh': m['cohort'] if m else ('Not matched' if org else 'No organisation'), 'code': m['code'] if m else None})
warn['helpline calls with no state'] += sum(1 for h in H if not h['state'])

# ---------- monthly group calls (headings only today) ----------
G = []
try:
    for r in table(sheet('monthly group'), ['Cohort', 'Date of Meeting', '# CSO Participated']):
        G.append({'coh': cohort_label(r('Cohort')) or txt(r('Cohort')), 'd': d_iso(r('Date of Meeting')), 'n': int(num(r('# CSO Participated')) or 0)})
except SystemExit: warn['monthly group calls sheet columns changed'] += 1

D = {'updated': datetime.datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC'), 'o2o': O, 'hel': H, 'grp': G}
print('1:1 sessions', len(O), '| helpline calls', len(H), '| group-call rows', len(G), '| matching list size', len(POOL), '(need-based', nb, ')')
print('1:1 sessions matched to an organisation:', MC['o2o'], '| helpline calls matched:', MC['hel'], '| organisation names not matched:', len(UNM))
for k, v in sorted(warn.items()): print('NOTE', k + ':', v)
if a.json_out: json.dump(D, open(a.json_out, 'w'), ensure_ascii=False)
if a.out:
    if not pw: raise SystemExit('Passphrase env var not set: ' + a.pass_env)
    json.dump(enc_obj(D, pw), open(a.out, 'w'))
