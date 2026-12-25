from collections import defaultdict
from model import read_data, stage1, stage2, keyed
D=read_data('ornek_veri.xlsx')
p=stage1(D,15)
s=stage2(D,p['rows'],15)
assert s['all_scheduled'],s['shortfalls']
target={(r['product'],r['week']):r['production'] for r in p['rows']}
actual=defaultdict(int)
mold=keyed(D,'MOLD_MASTER','mold')
ct=keyed(D,'CURE_TIME','product','machine')
for r in s['rows']:
    actual[r['product'],r['week']]+=r['quantity']
    m=mold[r['mold'],]
    assert m['min_lot_units']<=r['quantity']<=m['max_lot_units'],r
    import math
    assert r['end_min']-r['start_min']==math.ceil(r['quantity']*ct[r['product'],r['machine']]['tau_ih_min_per_unit']-1e-8),r
assert all(actual[k]==v for k,v in target.items()),(actual,target)
print('PASS q_b quantity bounds, weekly totals and cure durations;',len(s['rows']),'lots')
