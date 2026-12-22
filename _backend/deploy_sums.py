#!/usr/bin/env python3
# v7.758: dry-run сум експортів (Payment/Salary) для deploy.sh.
#   collect <out.json> [loc ...]  — відбиток кожного експорту по локаціях (паралельно); без loc — усі відкриті локації
#   compare <before.json> <after.json> — різниці n/sum/помилок; код виходу 3, якщо є, і список локацій у stdout останнім рядком
import json, os, subprocess, sys, urllib.parse
from concurrent.futures import ThreadPoolExecutor
U = 'https://script.google.com/macros/s/AKfycbyTSUVlaN4-PpXe47zCSmhVs0Qxy1FDXG_XsB4zcKNpqBxdhDtS9ibM4YFGkGjmPQDFWQ/exec'
TOK = open(os.path.expanduser('~/.config/mkids/cli_token')).read().strip()
def get(url=None, **k):
    url = url or U
    k.update({'action': 'deploySums', 'actorId': 1, 'token': TOK})
    for _ in range(2):
        r = subprocess.run(['curl', '-sL', '--max-time', '340', url + '?' + urllib.parse.urlencode(k)], capture_output=True, text=True).stdout
        try: return json.loads(r)
        except Exception: pass
    return {'ok': False, 'error': 'не JSON'}
def collect(out, locs):
    if not locs:
        r = get()
        if not r.get('ok') or 'locs' not in r: json.dump({'ok': False, 'error': r.get('error') or 'deploySums недоступний'}, open(out, 'w'), ensure_ascii=False); print('недоступно'); return
        locs = r['locs']
    with ThreadPoolExecutor(7) as ex: res = list(ex.map(lambda l: (l, get(loc=l)), locs))
    d = {'ok': True, 'locs': {l: (x.get('runs') if x.get('ok') else {'_': {'err': x.get('error') or x.get('code') or '?'}}) for l, x in res}}
    json.dump(d, open(out, 'w'), ensure_ascii=False, indent=1); print('%d локацій' % len(locs))
def key(v): return (v.get('n'), v.get('sum'), v.get('err'))
def compare(a, b):
    A, B = json.load(open(a)), json.load(open(b))
    if not A.get('ok') or not B.get('ok'): print('порівняння неможливе: до=%s після=%s' % (A.get('ok'), B.get('ok'))); return 0
    bad = []
    common = set(A['locs']) & set(B['locs']) if os.environ.get('ONLY_COMMON') == '1' else set(A['locs']) | set(B['locs'])   # перевірка частини локацій
    for loc in sorted(common):
        ra, rb = A['locs'].get(loc, {}), B['locs'].get(loc, {})
        for k in sorted(set(ra) | set(rb)):
            va, vb = ra.get(k, {}), rb.get(k, {})
            if key(va) != key(vb):
                bad.append(loc); print('  ✗ %s · %s: до n=%s сума=%s%s → після n=%s сума=%s%s' % (loc, k, va.get('n'), va.get('sum'), (' помилка ' + va['err']) if va.get('err') else '', vb.get('n'), vb.get('sum'), (' помилка ' + vb['err']) if vb.get('err') else ''))
    tot = lambda D: round(sum((v.get('sum') or 0) for r in D['locs'].values() for v in r.values()), 2)
    print('  суми dry-run: до %s, після %s; локацій з різницею: %d' % (tot(A), tot(B), len(set(bad))))
    if bad: print('LOCS ' + '\t'.join(sorted(set(bad)))); return 3
    return 0
# pair <out.json> <canary_exec_url> — стара (прод) і нова (канарка) версії рахують ОДНОЧАСНО на тих самих даних;
#   розбіжність перевіряється ще двічі (дані в робочий час рухаються); лишилась — код змінив суми, вихід 3
def pair(out, canary):
    r = get()
    if not r.get('ok') or 'locs' not in r: print('deploySums на проді недоступний — порівняння пропущено'); return 0
    locs = r['locs']
    def both(l):
        with ThreadPoolExecutor(2) as ex:
            a, b = ex.submit(get, None, loc=l), ex.submit(get, canary, loc=l)
            return a.result(), b.result()
    def diff(a, b):
        ra = a.get('runs') if a.get('ok') else {'_': {'err': a.get('error') or '?'}}
        rb = b.get('runs') if b.get('ok') else {'_': {'err': b.get('error') or '?'}}
        return [(k, ra.get(k, {}), rb.get(k, {})) for k in sorted(set(ra) | set(rb)) if key(ra.get(k, {})) != key(rb.get(k, {}))]
    with ThreadPoolExecutor(5) as ex: res = dict(zip(locs, ex.map(both, locs)))
    bad = {l: diff(*res[l]) for l in locs}; bad = {l: d for l, d in bad.items() if d}
    for attempt in range(2):
        if not bad: break
        again = {}
        for l in bad:
            d = diff(*both(l))
            if d: again[l] = d
        bad = again
    tot = lambda i: round(sum((v.get('sum') or 0) for l in locs for v in ((res[l][i].get('runs') or {}).values())), 2)
    json.dump({'locs': locs, 'old': {l: res[l][0] for l in locs}, 'new': {l: res[l][1] for l in locs}, 'bad': {l: [[k, a, b] for k, a, b in d] for l, d in bad.items()}}, open(out, 'w'), ensure_ascii=False, indent=1)
    print('  %d локацій · суми dry-run: стара %s, нова %s' % (len(locs), tot(0), tot(1)))
    for l, d in bad.items():
        for k, a, b in d: print('  ✗ %s · %s: стара n=%s сума=%s%s → нова n=%s сума=%s%s' % (l, k, a.get('n'), a.get('sum'), (' помилка ' + a['err']) if a.get('err') else '', b.get('n'), b.get('sum'), (' помилка ' + b['err']) if b.get('err') else ''))
    return 3 if bad else 0
if __name__ == '__main__':
    if sys.argv[1] == 'pair': sys.exit(pair(sys.argv[2], sys.argv[3]))
    if sys.argv[1] == 'collect': collect(sys.argv[2], sys.argv[3:])
    else: sys.exit(compare(sys.argv[2], sys.argv[3]))
