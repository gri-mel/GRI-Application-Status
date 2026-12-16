import sys, json, base64, os, argparse, datetime, secrets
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

def key(pw, salt):
    return PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=ITER).derive(pw.encode('utf8'))

def enc(rows, pw):
    salt, iv = os.urandom(16), os.urandom(12)
    pt = json.dumps({'rows': rows, 'updated': datetime.datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC')}, separators=(',', ':'), ensure_ascii=False).encode('utf8')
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
    ap.add_argument('--existing'); ap.add_argument('--pass-env', default='INTERNAL_PASS')
    a = ap.parse_args()
    pw = os.environ[a.pass_env]
    rows = rows_from_xlsx(a.xlsx)
    if a.existing and os.path.exists(a.existing):
        try:
            if dec(json.load(open(a.existing)), pw)['rows'] == rows:
                print('unchanged', len(rows)); sys.exit(0)
        except Exception:
            pass
    json.dump(enc(rows, pw), open(a.out, 'w'))
    print('changed', len(rows))
