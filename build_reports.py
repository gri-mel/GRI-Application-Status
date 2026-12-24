#!/usr/bin/env python3
"""Builds reports.enc.json for the public CSO status page.
Reads the Cohort 6 Master workbook (tabs 'src CSO NA' and 'NA key') and a private PIN list.
Each CSO's report is encrypted (PBKDF2-SHA256 + AES-GCM) with that CSO's own PIN. Prints counts only."""
import argparse, base64, hashlib, json, os, re, sys
import openpyxl
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes

SALT = 'gri-c6-status-v1'
K = 200000
THEMES = ['Governance', 'Staff and Culture', 'Finance', 'Policies', 'Control System', 'Legal Compliances', 'Program Systems', 'MEL', 'Fundraising', 'Communication']
DEV = re.compile(r'[\u0900-\u097F]')

def clean_code(c):
    return re.sub(r'[\s\-]+', '_', str(c or '').strip().upper())

def hcode(c):
    return hashlib.sha256((SALT + str(c).strip().lower()).encode()).hexdigest()

def split_lang(t):
    """(hindi, english) from a 'Hindi / English' string."""
    t = ' '.join(str(t or '').replace('\xa0', ' ').split())
    segs = re.split(r'\s*/\s*', t)
    h = [s for s in segs if DEV.search(s)]
    e = [s for s in segs if not DEV.search(s)]
    return ' / '.join(h), ' / '.join(e)

def enc(obj, pin):
    s = os.urandom(16); i = os.urandom(12)
    key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=s, iterations=K).derive(re.sub(r'[^A-Z0-9]', '', pin.upper()).encode())
    c = AESGCM(key).encrypt(i, json.dumps(obj, ensure_ascii=False, separators=(',', ':')).encode(), None)
    b = lambda x: base64.b64encode(x).decode()
    return {'s': b(s), 'i': b(i), 'c': b(c)}

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--master', required=True); ap.add_argument('--pins', required=True)
    ap.add_argument('--qmap', required=True); ap.add_argument('--outdir', required=True)
    a = ap.parse_args()
    qmap = {int(k): v for k, v in json.load(open(a.qmap)).items()}
    qtheme = {k: v['t'] for k, v in qmap.items()}
    wb = openpyxl.load_workbook(a.master, data_only=True)
    ws = wb['src CSO NA']; hdr = [c.value for c in ws[1]]
    pc = {int(re.sub(r'\D', '', str(x))): i for i, x in enumerate(hdr) if str(x).startswith('pts Q')}
    ci = hdr.index('CSO code (added by MEL)'); si = hdr.index('SOP score 1 to 4 (helper)')
    keyq = set(); keyen = {}
    for r in wb['NA key'].iter_rows(min_row=2, values_only=True):
        if r[0] is not None and str(r[0]).strip().isdigit():
            keyq.add(int(r[0])); keyen.setdefault(int(r[0]), ' '.join(str(r[2] or '').split()))
    qs = sorted(q for q in qtheme if q + 4 < len(hdr))
    # PIN list: first sheet, columns Code and PIN (header row)
    pw = openpyxl.load_workbook(a.pins, data_only=True).worksheets[0]
    ph = [str(c.value or '').strip().lower() for c in pw[1]]
    pcode, ppin = ph.index('code'), ph.index('pin')
    pins = {}
    for r in pw.iter_rows(min_row=2, values_only=True):
        if r[pcode] and r[ppin]: pins[clean_code(r[pcode])] = str(r[ppin]).strip()
    # newest scored submission per code (rows are oldest to newest)
    latest = {}
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r[0] or not r[ci]: continue
        if not isinstance(r[si], (int, float)): continue
        latest[clean_code(r[ci])] = r
    # public question list (questions are not secret)
    Qlist = []
    for q in qs:
        h, e = qmap[q]['h'], qmap[q]['e']
        Qlist.append([q, qtheme[q], h, e])
    reports = {}; nopin = 0
    for code, r in latest.items():
        pin = pins.get(code)
        if not pin: nopin += 1; continue
        qa = []; th = [dict(sc=[], ans=0, tot=0, na=0, loc=0, un=0) for _ in THEMES]
        for q in qs:
            t = qtheme[q]; v = r[q + 4]; has = v not in (None, '') and str(v).strip() != ''
            p = r[pc[q]] if q in pc and isinstance(r[pc[q]], (int, float)) else None
            if q in keyq:
                th[t]['tot'] += 1
                if has: th[t]['ans'] += 1
                else: th[t]['un'] += 1
                if p is not None: th[t]['sc'].append(p)
                elif has:
                    if t == 7 and 69 <= q <= 75: th[t]['loc'] += 1
                    else: th[t]['na'] += 1
            qa.append([int(p) if p is not None else None, ' '.join(str(v).replace('\xa0', ' ').split()) if has else None])
        allv = [x for t in th for x in t['sc']]
        if not allv: continue
        tt = []
        for i, t in enumerate(th):
            rem = []
            if t['na']: rem.append('%d question%s not applicable (not counted against you)' % (t['na'], '' if t['na'] == 1 else 's'))
            if t['loc']: rem.append('%d answered as local or community-rooted practice' % t['loc'])
            if t['un']: rem.append('%d left unanswered' % t['un'])
            if t['sc'] and len(t['sc']) <= 4: rem.append('only %d scored questions in this area, so each answer shifts the score a lot' % len(t['sc']))
            dist = [sum(1 for x in t['sc'] if round(x) == k) for k in (1, 2, 3, 4)]
            tt.append({'n': THEMES[i], 's': round(sum(t['sc']) / len(t['sc']), 2) if t['sc'] else None, 'a': t['ans'], 'b': t['tot'], 'd': dist, 'r': '; '.join(rem) if rem else 'All questions answered'})
        reports[hcode(code)] = enc({'org': split_lang(r[5])[1] or split_lang(r[5])[0], 'sub': str(r[2] or '')[:10], 'o': round(sum(allv) / len(allv), 2), 'ans': sum(t['ans'] for t in th), 'tot': sum(t['tot'] for t in th), 't': tt, 'a': qa}, pin)
    os.makedirs(a.outdir, exist_ok=True)
    for f in os.listdir(a.outdir):
        if f.endswith('.json'): os.remove(os.path.join(a.outdir, f))
    json.dump({'k': K, 'q': Qlist}, open(os.path.join(a.outdir, 'q.json'), 'w'), ensure_ascii=False, separators=(',', ':'))
    for h, e in reports.items(): json.dump(e, open(os.path.join(a.outdir, h + '.json'), 'w'), separators=(',', ':'))
    print('reports %d | codes without a PIN %d | PIN rows %d' % (len(reports), nopin, len(pins)))

main()
