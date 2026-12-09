"""Reproduce audit observations without starting the Streamlit UI."""
import ast
import math
from datetime import date, timedelta
from pathlib import Path

class AuditDate(date):
    @classmethod
    def today(cls):
        return cls(2026, 12, 1)

tree = ast.parse(Path(__file__).with_name('analysis_core.py').read_text(encoding='utf-8-sig'))
names = {'cs', 'sn', 'mo_num', 'mo_year', 'assign_demand_abc', 'run_analysis'}
nodes = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name in names]
env = dict(math=math, date=AuditDate, timedelta=timedelta)
for n in tree.body:
    if isinstance(n, ast.Assign):
        for target in n.targets:
            if isinstance(target, ast.Name) and target.id in {'UA_MO', 'BUILT_IN_K'}:
                env[target.id] = ast.literal_eval(n.value)
exec(compile(ast.Module(body=nodes, type_ignores=[]), 'app.py', 'exec'), env)
months = [f'{m} 2026 р' for m in ['Червень', 'Липень', 'Серпень', 'Вересень', 'Жовтень', 'Листопад']]
params = dict(mg_min=35, lead=14, safety=30, safety60=60, a_mult=1.3,
              mg_a=50, min_months=6, min_qty=12, avail_alpha=.7,
              lambda_val=.25, low_avail=20, disc_thr=10)

def run(values, labels=months, days=30, prices=None, **overrides):
    p = dict(params, **overrides)
    data = {'X': {'name': 'Test', 'months': dict(zip(labels, values))}}
    av = {'X': {m: days for m in labels}}
    return env['run_analysis'](data, labels, {}, av, prices or {}, p)

# Five low-margin months still satisfy the six-month regular-demand gate.
r = run([(30, 10)] * 5 + [(30, 40)])
assert not r['regular'] and len(r['sporadic']) == 1
assert run([(30, 10)] * 6)['excl_mg'][0]['avg_margin'] == 10
print('PASS: low-margin months do not qualify as regular demand; all-low-margin SKU excluded')

# Recent zero-sales months disappear from the demand denominator.
values = [(30, 40)] * 3 + [(0, None)] * 3
r = run(values, min_months=2)['regular'][0]
weights = [math.exp(.25 * (i - 5)) for i in range(6)]
expected = sum(q*w for (q, _), w in zip(values, weights)) / (30 * sum(weights))
assert abs(r['avg_day'] - expected) < .0001
print('PASS: zero-sales months reduce daily demand to', r['avg_day'])

# Historical results depend on the order of columns, rather than month dates.
forward = run([(5, 40), (10, 40), (20, 40), (30, 40), (40, 40), (50, 40)])['regular'][0]
backward = run([(50, 40), (40, 40), (30, 40), (20, 40), (10, 40), (5, 40)], list(reversed(months)))['regular'][0]
assert forward == backward
print('PASS: reversed columns produce identical results:', forward['rec'], 'units')

# The availability multiplier reduces a constant observed daily sales rate.
full = run([(30, 40)] * 6)['regular'][0]
scarce = run([(3, 40)] * 6, days=3)['regular'][0]
assert full['avg_day'] == scarce['avg_day'] == 1
print('Same daily sales, 100% versus 10% availability:', full['rec'], 'versus', scarce['rec'], 'units')

# Each sidebar control is checked on data where its condition is active.
def row(**kw):
    return run([(30, 55)] * 6, **kw)['regular'][0]

for key, value in [('lead', 25), ('safety', 60), ('a_mult', 1.8), ('mg_a', 60)]:
    assert row()['rec'] != row(**{key: value})['rec'], key
    print('PASS sidebar:', key, row()['rec'], '->', row(**{key: value})['rec'])
assert not run([(30, 40)] * 6, mg_min=45)['regular']
print('PASS sidebar: mg_min filters demand')

discount_prices = {'X': (10, True, 20)}
base = row(prices=discount_prices)
assert base['rec_60'] != row(prices=discount_prices, safety60=80)['rec_60']
assert row(prices=discount_prices, disc_thr=25)['rec_60'] == 0
deep_prices = {'X': (10, True, 45)}
assert row(prices=deep_prices)['rec_60'] != row(prices=deep_prices, safety90=120)['rec_60']
assert row(prices=deep_prices)['rec_60'] != row(prices=deep_prices, disc_thr2=50)['rec_60']
print('PASS sidebar: disc_thr, safety60, disc_thr2, safety90')

# A base safety change deliberately does not override an active discount horizon.
assert base['rec_60'] == row(prices=discount_prices, safety=60)['rec_60']
assert run([(30, 40)] * 6, min_months=7)['sporadic']
assert run([(30, 40)] * 6, min_qty=181)['sporadic']
assert run([(3, 40)] * 6, days=3, avail_alpha=1)['regular'][0]['rec'] != scarce['rec']
growing = [(q, 40) for q in [5, 10, 20, 30, 40, 50]]
assert run(growing, lambda_val=.5)['regular'][0]['rec'] != forward['rec']
assert row(low_avail=101)['low_avail'] != row()['low_avail']
print('PASS sidebar: min_months, min_qty, avail_alpha, lambda_val, low_avail')

# Verify the UI passes widget values directly into the actual analysis parameters.
ui_tree = ast.parse(Path(__file__).with_name('app.py').read_text(encoding='utf-8-sig'))
params_node = next(n for n in ui_tree.body if isinstance(n, ast.Assign)
                   and any(isinstance(t, ast.Name) and t.id == 'params' for t in n.targets))
links = {k.arg: k.value.id for k in params_node.value.keywords}
for key, widget in {'mg_min':'mg_min', 'mg_a':'mg_a', 'a_mult':'a_mult',
                    'lead':'lead', 'safety':'safety', 'safety60':'safety60',
                    'safety90':'safety90', 'disc_thr':'disc_thr', 'disc_thr2':'disc_thr2',
                    'avail_alpha':'avail_alpha', 'lambda_val':'lambda_val',
                    'min_months':'min_months', 'min_qty':'min_qty',
                    'low_avail':'low_avail'}.items():
    assert links[key] == widget
print('PASS: sidebar widget values are wired to calculation parameters')

