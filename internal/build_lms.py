"""Builds the LMS portal data (no names, no emails) from 'LMS Enrollment Data.xlsx' and encrypts it.
Usage: python3 internal/build_lms.py --xlsx <file> --out internal/lms.enc.json [--pass-env INTERNAL_PASS] [--json-out lms.json]
Only totals and counts are read: tabs 'Dashboard Charts', 'Dashboard', 'Session Services', 'Enrolment Summary'."""
import sys, os, json, argparse, datetime, re
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
ap = argparse.ArgumentParser()
ap.add_argument('--xlsx', required=True); ap.add_argument('--out'); ap.add_argument('--pass-env', default='INTERNAL_PASS'); ap.add_argument('--json-out')
a = ap.parse_args()
wb = openpyxl.load_workbook(a.xlsx, data_only=True)
DC, DB, SS, ES = wb['Dashboard Charts'], wb['Dashboard'], wb['Session Services'], wb['Enrolment Summary']
def num(v):
    if v is None or v == '': return None
    try:
        f = float(v); return int(f) if f == int(f) else round(f, 4)
    except Exception: return None
def txt(v): return ' '.join(str(v).replace('\xa0', ' ').split()) if v is not None else ''
def find(ws, col, label, start=1, exact=False):
    for r in range(start, ws.max_row + 1):
        v = txt(ws.cell(r, col).value)
        if (v == label) if exact else v.startswith(label): return r
    raise SystemExit('Label not found: ' + label)
def block(ws, col, hdr_label, ncols, start=1, stop_blank=True, stop_labels=()):
    r = find(ws, col, hdr_label, start, True) + 1; out = []
    while r <= ws.max_row:
        k = txt(ws.cell(r, col).value)
        if not k or any(k.startswith(s) for s in stop_labels): break
        out.append([k] + [ws.cell(r, col + i).value for i in range(1, ncols)]); r += 1
    return out
mlabel = lambda d: d.strftime('%b %Y') if isinstance(d, (datetime.date, datetime.datetime)) else txt(d)
R = 18  # column R
D = {'updated': datetime.date.today().isoformat()}
def sect(ws, col, title, ncols, hdr=1, labels_stop=()):
    """rows below a section title: skips `hdr` header row(s); stops at a blank row"""
    r = find(ws, col, title) + 1 + hdr; out = []
    while r <= ws.max_row:
        k = ws.cell(r, col).value
        if k is None or txt(k) == '': break
        out.append([k] + [ws.cell(r, col + i).value for i in range(1, ncols)]); r += 1
    return out
g = []
for col, lab in [(2, 'Learners'), (5, 'Organisations'), (8, 'States / UTs'), (11, 'Courses'), (14, 'Live sessions')]:
    g.append({'label': lab, 'value': num(DC.cell(5, col).value if num(DC.cell(5, col).value) is not None else DC.cell(6, col).value), 'note': [txt(x) for x in str(DC.cell(7, col).value or '').split('\n') if txt(x)]})
D['glance'] = g
cat = []
r = 5
while txt(DC.cell(r, R).value):
    row = [DC.cell(r, R + i).value for i in range(9)]
    cat.append({'n': txt(row[0]), 'o': [num(x) for x in row[1:5]], 'l': [num(x) for x in row[5:9]]}); r += 1
D['cat'] = cat
D['courses'] = [{'n': txt(r[0]), 'enrolled': num(r[1]), 'completed': num(r[2])} for r in sect(DC, R, 'Course-wise data', 3)]
sess = {}
for r in sect(DC, R, 'Live session data', 4): sess[txt(r[0])] = {'orgs': num(r[2]), 'rating': num(r[3])}
D['sessions'] = []
for r in range(4, 40):
    n = txt(SS.cell(r, 2).value)
    if not n: break
    d = SS.cell(r, 3).value
    D['sessions'].append({'n': n, 'date': d.strftime('%Y-%m-%d') if hasattr(d, 'strftime') else txt(d), 'service': txt(SS.cell(r, 4).value), 'learners': num(SS.cell(r, 5).value), **sess.get(n, {'orgs': None, 'rating': None})})
D['sessions'].sort(key=lambda s_: s_['date'])
D['repeat'] = [{'n': txt(r[0]), 'learners': num(r[1]), 'orgs': num(r[2])} for r in sect(DC, R, 'Repeat attendance data', 3) if re.match(r'^\d+ sessions?$', txt(r[0]))]
D['monthly'] = [{'m': mlabel(r[0]), 'learners': num(r[1]), 'orgs': num(r[2])} for r in sect(DC, R, 'Monthly registrations', 3) if isinstance(r[0], (datetime.date, datetime.datetime))]
D['catSplit'] = [{'n': txt(r[0]), 'learners': num(r[1]), 'orgs': num(r[2])} for r in sect(DC, R, 'Category split chart data', 3)]
D['cohortSplit'] = [{'n': txt(r[0]), 'learners': num(r[1]), 'orgs': num(r[2])} for r in sect(DC, R, 'Cohort split chart data', 3)]
D['orgSize'] = [{'n': txt(r[0]), 'orgs': num(r[1]), 'learners': num(r[2])} for r in sect(DC, R, 'Organisations by number of l', 3)]
D['states'] = [{'s': txt(r[1]), 'n': num(r[2])} for r in sect(DC, R, 'Learners by state', 3) if num(r[2]) is not None]
D['deviceTotal'] = [{'n': txt(r[0]), 'learners': num(r[1])} for r in sect(DC, R, 'Device used to join', 2) if num(r[1]) is not None]
D['deviceNote'] = txt(DC.cell(find(DC, R, 'Device data captured'), R).value)
D['deviceService'] = [{'n': txt(r[0]), 'desk': num(r[1]), 'android': num(r[2]), 'ios': num(r[3])} for r in sect(DC, R, 'Device by service', 4)]
D['deviceSession'] = [{'n': txt(r[0]), 'desk': num(r[1]), 'android': num(r[2]), 'ios': num(r[3])} for r in sect(DC, R, 'Device by session', 4)]
hr = find(SS, 7, 'Month', 1, True); names = []; c = 8
while txt(SS.cell(hr, c).value): names.append(txt(SS.cell(hr, c).value)); c += 1
svc = []; rr = hr + 1
while isinstance(SS.cell(rr, 7).value, (datetime.date, datetime.datetime)):
    svc.append({'m': mlabel(SS.cell(rr, 7).value), 'v': [num(SS.cell(rr, 8 + i).value) or 0 for i in range(len(names))]}); rr += 1
D['svcMonth'] = {'services': names, 'rows': svc}
hm = []; r = find(ES, 1, 'Headline Metrics', 1, True) + 1
while txt(ES.cell(r, 1).value) and not txt(ES.cell(r, 1).value).startswith('Learners by Number'):
    hm.append({'k': txt(ES.cell(r, 1).value), 'v': num(ES.cell(r, 2).value)}); r += 1
D['enrHead'] = hm
r = find(ES, 1, 'Learners by Number') + 2; bc = []
while txt(ES.cell(r, 1).value) and txt(ES.cell(r, 1).value) != 'Total':
    bc.append({'n': txt(ES.cell(r, 1).value), 'learners': num(ES.cell(r, 2).value)}); r += 1
D['enrByCount'] = bc
r = find(ES, 1, 'Course-wise') + 1; hdr = [txt(ES.cell(r, c).value) for c in range(1, 13)]
D['enrCourseHdr'] = [h for h in hdr if h]
r += 1; ec = []
while txt(ES.cell(r, 1).value) and txt(ES.cell(r, 1).value) != 'Total':
    ec.append({'n': txt(ES.cell(r, 1).value), 'v': [num(ES.cell(r, c).value) for c in range(2, 1 + len(D['enrCourseHdr']))]}); r += 1
D['enrCourse'] = ec
txt_all = json.dumps(D, ensure_ascii=False)
assert '@' not in txt_all, 'an email address slipped into the data'
if a.json_out: json.dump(D, open(a.json_out, 'w', encoding='utf8'), ensure_ascii=False, separators=(',', ':'))
if a.out:
    from build_internal import enc_obj
    json.dump(enc_obj(D, os.environ[a.pass_env]), open(a.out, 'w'))
print('sessions', len(D['sessions']), 'courses', len(D['courses']), 'states', len(D['states']))
