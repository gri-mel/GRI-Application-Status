import sys, os, json, re, argparse, datetime, urllib.parse
import openpyxl
sys.path.insert(0, os.path.dirname(__file__))
from build_internal import enc_obj, dec
FOLDER = 'https://soulscale.sharepoint.com/sites/GRI/Shared%20Documents/Grassroots%20Resilience%20Institute/GRI/MEL/04%20Cohort%20Need%20Assessment/Cohort-6%20Need%20Assessment/Application%20process/CSO%20Application%20process%20-%20C6'
NA_URL = 'https://soulscale.sharepoint.com/:x:/s/GRI/cQq8a-mz0Tw9QIphDf6gFGwSEgUDp440H92hY-8htPIDh8xzMw?nav=MTVfezAwMDAwMDAwLTAwMDEtMDAwMC0wMDAwLTAwMDAwMDAwMDAwMH0'
C5_APP_URL = 'https://soulscale.sharepoint.com/sites/GRI/Shared%20Documents/Grassroots%20Resilience%20Institute/GRI/GRI%20New%20Version/Partner%20Organizations/Cohort%20Partners/Cohort%205/Onboarding%20Process%20Documents/C-5%20Application%20Data.xlsx'
NA_FILE = 'संस्था की आवश्यकताओं का आकलन कोहॉर्ट-6 _ Organizational Needs Assessment Cohort-6.xlsx'
def code(v): return re.sub(r'[\s\-]+', '_', str(v or '').strip().upper())
def ts(v):
    if isinstance(v, datetime.datetime): return v.strftime('%Y-%m-%d %H:%M')
    return str(v or '')[:16]
def build(path, since):
    wb = openpyxl.load_workbook(path, data_only=True)
    apps, na = {}, {}
    ws = wb['src Application']
    for r in ws.iter_rows(min_row=2, values_only=True):
        c = code(r[0])
        if not c: continue
        f = str(r[1] or '')
        carried = '.xlsx' in f.lower()   # application carried over from the Cohort 5 application sheet
        apps[c] = {'received': ts(r[2]), 'file': f, 'url': C5_APP_URL if carried else FOLDER + '/' + urllib.parse.quote(f), 'carried': carried}
    ws = wb['src CSO NA']
    head = [str(c.value or '') for c in ws[1]]
    ci = next(i for i, h in enumerate(head) if h.startswith('CSO code (added by MEL)'))
    for n, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if r[0] in (None, ''): continue
        c = code(r[ci])
        if not c: continue
        na[c] = {'received': ts(r[2]), 'row': n, 'id': str(r[0])}   # newest response wins
    out = []
    for c in sorted(set(apps) | set(na)):
        a, b = apps.get(c), na.get(c)
        out.append({'code': c, 'app': a, 'na': b,
                    'newApp': bool(a and since and a['received'] > since),
                    'newNa': bool(b and since and b['received'] > since)})
    return {'items': out, 'naUrl': NA_URL, 'since': since,
            'updated': datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}
if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('--xlsx'); ap.add_argument('--out'); ap.add_argument('--pass-env', default='INTERNAL_PASS')
    ap.add_argument('--existing'); ap.add_argument('--since', default='')
    a = ap.parse_args()
    pw = os.environ[a.pass_env]
    since = a.since
    if not since and a.existing and os.path.exists(a.existing):
        try: since = dec(json.load(open(a.existing)), pw)['updated']
        except Exception: pass
    obj = build(a.xlsx, since)
    json.dump(enc_obj(obj, pw), open(a.out, 'w'))
    print('items', len(obj['items']), 'new app', sum(i['newApp'] for i in obj['items']), 'new na', sum(i['newNa'] for i in obj['items']))
