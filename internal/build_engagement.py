import sys, json, os, argparse, datetime
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from build_internal import enc_obj
ap = argparse.ArgumentParser()
ap.add_argument('--json', required=True, help='engagement_dashboard.json (code-keyed, no names or emails)')
ap.add_argument('--out', required=True)
ap.add_argument('--pass-env', default='INTERNAL_PASS')
a = ap.parse_args()
d = json.load(open(a.json, encoding='utf8'))
assert isinstance(d.get('sessions'), list) and isinstance(d.get('cso'), dict)
d['updated'] = datetime.datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC')
json.dump(enc_obj(d, os.environ[a.pass_env]), open(a.out, 'w'))
print('sessions', len(d['sessions']), 'csos', len(d['cso']))
