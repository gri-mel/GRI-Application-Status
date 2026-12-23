import re, sys, json, base64, os, argparse, datetime, secrets
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
import openpyxl

ITER = 600000
SCORES = ['CSO NA score', 'DD report score', 'GRI NA score', '360 score']

def rows_from_xlsx(path):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=False)
    ws = wb['Dashboard data']
    head = [str(c.value).strip() if c.value is not None else '' for c in ws[1]]
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        o = {}
        for h, v in zip(head, r):
            if not h or h == 'Comments' or h.startswith(('Application:', 'Needs assessment:', 'Internal review:', 'GRI visit report:', 'GRI needs assessment:')):
                continue
            if h in SCORES:
                o[h] = round(float(v), 6) if isinstance(v, (int, float)) else ''
            elif v is None:
                o[h] = ''
            elif isinstance(v, float) and v == int(v):
                o[h] = str(int(v))
            else:
                o[h] = str(v).strip()
        if not o.get('CSO code'):
            continue
        if o.get('State'):
            o['State'] = o['State'].split('/')[-1].strip()
        if o.get('Still waiting for'):
            o['Still waiting for'] = ', '.join(x.strip() for x in o['Still waiting for'].replace('  ', ',').split(',') if x.strip())
        if o.get('Data source') == 'Dummy' and o.get('Organisation') and 'dummy' not in o['Organisation'].lower():
            o['Organisation'] += ' (dummy)'
        o['Cohort'] = o.get('Cohort') or ('Unassigned' if 'Cohort' in head else 'C6')
        out.append(o)
    return out

def _norm(h):
    return ' '.join(str(h or '').replace('\xa0', ' ').split()).lower()

def _cohort(v):
    v = str(v or '').strip()
    if v.upper().startswith('C-') or v.upper().startswith('C '):
        return 'C' + v[2:].strip()
    return v

def codes_from_xlsx(path):
    """ID-Code -> {org, cohort, state} from the Profile_Data sheet of the Program details file."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb['Profile_Data'] if 'Profile_Data' in wb.sheetnames else wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = [_norm(c) for c in next(it)]
    ix = lambda name: head.index(name) if name in head else None
    ic, io, ico, ist = ix('id-code'), ix('name of organisation'), ix('cohort'), ix('state')
    out = {}
    for r in it:
        c = str(r[ic]).strip().upper() if ic is not None and r[ic] else ''
        if not c:
            continue
        out[c] = {'org': str(r[io] or '').strip() if io is not None else '',
                  'cohort': _cohort(r[ico]) if ico is not None else '',
                  'state': str(r[ist] or '').strip().split('/')[-1].strip() if ist is not None else ''}
    return out

def _multi(v):
    return [x.strip() for x in str(v or '').replace('\xa0', ' ').split(';') if x.strip()]

def visits_from_xlsx(path, codes):
    """One record per GRI field-visit form response. The CSO code column is the link to a CSO."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    head = [_norm(c.value) for c in ws[1]]
    def col(*starts):
        for s in starts:
            for i, h in enumerate(head):
                if h.startswith(s):
                    return i
        return None
    C = {'id': col('id'), 'met': col('who did you meet'), 'place': col('where did the visit'), 'orient': col("how would you describe the founder"),
         'open': col('how open is the leadership'), 'comm': col('how would you describe the relationship'), 'reach': col("does the organisation's work reach"),
         'records': col('are records of community'), 'needs': col('top 3 immediate'), 'concerns': col('concerns that need'),
         'rec': col('any recommendation'), 'change': col('if no recommendation'), 'summary': col('overall summary'),
         'observer': col("gri observer"), 'orgname': col("cso's name"), 'repname': col("cso representative's name"),
         'repdes': col("cso representative's designation"), 'shared': col('findings shared'), 'date': col('date of the visit'),
         'code': col('cso code', 'cso id', 'id-code')}
    out = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        g = lambda k: row[C[k]] if C[k] is not None and C[k] < len(row) else None
        if all(v in (None, '') for v in row):
            continue
        d = g('date')
        d = d.strftime('%Y-%m-%d') if hasattr(d, 'strftime') else str(d or '').strip()[:10]
        code = ''
        for i, h in enumerate(head):
            if h.startswith(("cso code", "cso's code", 'cso id', 'id-code')) and i < len(row) and str(row[i] or '').strip():
                code = str(row[i]).strip().upper(); break
        info = codes.get(code, {})
        t = lambda k: ' '.join(str(g(k) or '').replace('\xa0', ' ').split())
        out.append({'id': t('id'), 'date': d, 'observer': t('observer'), 'code': code, 'org': info.get('org') or t('orgname'),
                    'cohort': info.get('cohort', ''), 'state': info.get('state', ''),
                    'met': _multi(g('met')), 'place': _multi(g('place')), 'orient': t('orient'), 'open': t('open'), 'comm': t('comm'),
                    'reach': t('reach'), 'records': t('records'), 'needs': _multi(g('needs')), 'concerns': _multi(g('concerns')),
                    'rec': str(g('rec') or '').strip(), 'change': str(g('change') or '').strip(), 'summary': str(g('summary') or '').strip(),
                    'repname': t('repname'), 'repdes': t('repdes'), 'shared': t('shared')})
    out.sort(key=lambda v: v['date'], reverse=True)
    return out

def past_from_xlsx(path):
    """Past field-visit reports (pre Oct), one record per row of the 'Past field visits' sheet (built by parse_field_visit_pdfs.py)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb['Past field visits'] if 'Past field visits' in wb.sheetnames else wb.worksheets[0]
    head = [str(c.value or '').strip() for c in ws[1]]
    ix = {h: i for i, h in enumerate(head)}
    def find(*starts):
        for st in starts:
            for h, i in ix.items():
                if h.lower().startswith(st.lower()):
                    return i
        return None
    C = {k: find(v) for k, v in {'file': 'Source file', 'obs': 'Observer', 'vd': 'Visit date', 'by': 'Report prepared by', 'rd': 'Report date', 'org': 'Organisation',
         'code': 'CSO code', 'state': 'State', 'addr': 'Address', 'since': 'Active since'}.items()}
    qcols = [(i, h) for h, i in ix.items() if re.match(r'^Q\d+\.', h)]
    qcols.sort(key=lambda x: int(re.match(r'^Q(\d+)\.', x[1]).group(1)))
    def iso(v):
        return v.strftime('%Y-%m-%d') if hasattr(v, 'strftime') else str(v or '').strip()[:10]
    out = []
    for n, row in enumerate(ws.iter_rows(min_row=2, values_only=True), 1):
        if all(v in (None, '') for v in row):
            continue
        g = lambda k: ' '.join(str(row[C[k]] if C[k] is not None and C[k] < len(row) and row[C[k]] is not None else '').split())
        qa = []
        for i, h in qcols:
            q = re.sub(r'^Q\d+\.\s*', '', h); no = int(re.match(r'^Q(\d+)\.', h).group(1))
            a = str(row[i] if i < len(row) and row[i] is not None else '').strip()
            qa.append([no, q, a])
        out.append({'id': 'P%02d' % n, 'past': True, 'date': iso(row[C['vd']]) if C['vd'] is not None else '', 'observer': g('obs'), 'code': g('code').upper(), 'org': g('org'),
                    'cohort': '', 'state': g('state'), 'met': [], 'place': [], 'orient': '', 'open': '', 'comm': '', 'reach': '', 'records': '', 'needs': [], 'concerns': [],
                    'rec': '', 'change': '', 'summary': '', 'repname': '', 'repdes': '', 'shared': '',
                    'pby': g('by'), 'prd': iso(row[C['rd']]) if C['rd'] is not None else '', 'paddr': g('addr'), 'psince': g('since'), 'qa': qa})
    out.sort(key=lambda v: v['date'], reverse=True)
    return out

def key(pw, salt):
    return PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=ITER).derive(pw.encode('utf8'))

def enc(rows, pw, visits=None):
    salt, iv = os.urandom(16), os.urandom(12)
    pt = json.dumps({'rows': rows, 'visits': visits or [], 'updated': datetime.datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC')}, separators=(',', ':'), ensure_ascii=False).encode('utf8')
    ct = AESGCM(key(pw, salt)).encrypt(iv, pt, None)
    b = lambda x: base64.b64encode(x).decode()
    return {'v': 1, 'iter': ITER, 'salt': b(salt), 'iv': b(iv), 'ct': b(ct)}

def enc_obj(obj, pw):
    salt, iv = os.urandom(16), os.urandom(12)
    pt = json.dumps(obj, separators=(',', ':'), ensure_ascii=False).encode('utf8')
    ct = AESGCM(key(pw, salt)).encrypt(iv, pt, None)
    b = lambda x: base64.b64encode(x).decode()
    return {'v': 1, 'iter': ITER, 'salt': b(salt), 'iv': b(iv), 'ct': b(ct)}

def dec(doc, pw):
    b = base64.b64decode
    pt = AESGCM(key(pw, b(doc['salt']))).decrypt(b(doc['iv']), b(doc['ct']), None)
    return json.loads(pt)

if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('--xlsx', required=True); ap.add_argument('--out', required=True)
    ap.add_argument('--visits-xlsx'); ap.add_argument('--past-xlsx'); ap.add_argument('--codes-xlsx'); ap.add_argument('--existing'); ap.add_argument('--pass-env', default='INTERNAL_PASS')
    a = ap.parse_args()
    pw = os.environ[a.pass_env]
    rows = rows_from_xlsx(a.xlsx)
    visits = []
    if a.visits_xlsx:
        visits = visits_from_xlsx(a.visits_xlsx, codes_from_xlsx(a.codes_xlsx) if a.codes_xlsx else {})
    if a.existing and os.path.exists(a.existing):
        try:
            old = dec(json.load(open(a.existing)), pw)
            if old['rows'] == rows and (not a.visits_xlsx or [v for v in old.get('visits', []) if not v.get('past')] == visits) and (not a.past_xlsx or [v for v in old.get('visits', []) if v.get('past')] == past_from_xlsx(a.past_xlsx)):
                print('unchanged', len(rows), len(visits)); sys.exit(0)
        except Exception:
            pass
    if not a.visits_xlsx and a.existing and os.path.exists(a.existing):
        try:
            visits = dec(json.load(open(a.existing)), pw).get('visits', [])
        except Exception:
            pass
    # past field-visit reports (pre Oct): taken from --past-xlsx when given, otherwise kept as they were
    oldpast = []
    if a.existing and os.path.exists(a.existing):
        try:
            oldpast = [v for v in dec(json.load(open(a.existing)), pw).get('visits', []) if v.get('past')]
        except Exception:
            pass
    visits = [v for v in visits if not v.get('past')] + (past_from_xlsx(a.past_xlsx) if a.past_xlsx else oldpast)
    json.dump(enc(rows, pw, visits), open(a.out, 'w'))
    print('changed', len(rows), len(visits))
