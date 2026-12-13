"""Compare every cleaned line, and the report totals, with the known correct answers that the
data generator wrote next to the messy export. Run after recalculating the workbook."""
import json, collections, sys
from datetime import date
from openpyxl import load_workbook

truth = json.load(open('data/truth.json'))
wb = load_workbook('Self_Cleaning_Monthly_Report.xlsx', data_only=True)
cl = wb['Clean']; rp = wb['Report']; ck = wb['Checks']
bad = 0; n = 0; fields = 0
rows = list(cl.iter_rows(min_row=2, max_row=1 + len(truth), values_only=True))
for i, (t, r) in enumerate(zip(truth, rows)):
    n += 1
    got_status = r[15]
    if got_status != t['status']:
        bad += 1; print('STATUS', i + 2, 'excel', got_status, 'truth', t['status']); continue
    if t['status'] != 'Used': continue
    exp = {1: date.fromisoformat(t['date']), 2: t['invoice'], 3: t['branch'], 4: t['customer'], 5: t['product'], 6: t['category'],
           7: t['qty'], 8: t['amount'], 9: t['payment'], 10: t['type'], 11: t.get('note', '')}
    for c, v in exp.items():
        g = r[c]
        if g is None: g = ''          # a formula that returns "" is read back as None
        if c == 1: g = g.date() if hasattr(g, 'date') else g
        ok = abs(g - v) < 1e-9 if isinstance(v, (int, float)) and isinstance(g, (int, float)) else g == v
        fields += 1
        if not ok:
            bad += 1; print('FIELD', i + 2, cl.cell(1, c + 1).value, 'excel', repr(g), 'truth', repr(v))
extra = [r for r in cl.iter_rows(min_row=2 + len(truth), max_row=3001, values_only=True) if any(x not in (None, '') for x in r)]
print(f'{n} lines compared, {fields} cleaned fields compared, {bad} mismatches; unexpected values in unused rows: {len(extra)}')

# report totals for the report month (Nov 2026) from the truth
month = lambda t: t['date'][:7]
used = [t for t in truth if t['status'] == 'Used']
nov = [t for t in used if month(t) == '2026-11']; octo = [t for t in used if month(t) == '2026-10']
net = sum(t['amount'] for t in nov)
gross = sum(t['amount'] for t in nov if t['type'] == 'Sale'); ret = sum(t['amount'] for t in nov if t['type'] == 'Return')
inv = len({t['invoice'] for t in nov if t['type'] == 'Sale'})
checks = [('Net sales', rp['B9'].value, net), ('Gross sales', rp['D9'].value, gross), ('Returns', rp['F9'].value, ret),
          ('Invoices', rp['H9'].value, inv), ('Average invoice', rp['J9'].value, gross / inv),
          ('Change on October', rp['L9'].value, net / sum(t['amount'] for t in octo) - 1)]
for name, got, exp in checks:
    ok = abs(got - exp) < 1e-6; bad += 0 if ok else 1
    print(f'{name:20s} excel {got:>16,.4f}  truth {exp:>16,.4f}  {"OK" if ok else "MISMATCH"}')
by = collections.defaultdict(float)
for t in nov: by[t['branch']] += t['amount']
for r in range(28, 33):
    b = rp.cell(r, 2).value; g = rp.cell(r, 3).value
    ok = abs(g - by[b]) < 1e-6; bad += 0 if ok else 1
    print(f'{b:10s} excel {g:>14,.2f}  truth {by[b]:>14,.2f}  {"OK" if ok else "MISMATCH"}')
prod = collections.defaultdict(float)
for t in nov: prod[t['product']] += t['amount']
top = sorted(prod.items(), key=lambda x: -x[1])[:8]
for k, (p, v) in enumerate(top):
    gp, gv = rp.cell(37 + k, 2).value, rp.cell(37 + k, 4).value
    ok = gp == p and abs(gv - v) < 1e-6; bad += 0 if ok else 1
    print(f'top {k + 1}: excel {gp} {gv:,.2f} | truth {p} {v:,.2f} | {"OK" if ok else "MISMATCH"}')
cust = collections.defaultdict(float)
for t in nov:
    if not t.get('note'): cust[t['customer']] += t['amount']
topc = sorted(cust.items(), key=lambda x: -x[1])[:5]
for k, (c, v) in enumerate(topc):
    gc, gv = rp.cell(37 + k, 8).value, rp.cell(37 + k, 10).value
    ok = gc == c and abs(gv - v) < 1e-6; bad += 0 if ok else 1
    print(f'cust {k + 1}: excel {gc} {gv:,.2f} | truth {c} {v:,.2f} | {"OK" if ok else "MISMATCH"}')
print('Checks tab:', [(ck.cell(r, 2).value.strip(), ck.cell(r, 3).value) for r in range(6, 15)])
print('Fix list:', [[ck.cell(r, c).value for c in range(2, 7)] for r in range(26, 34) if ck.cell(r, 2).value])
print('New names (first 5):', [[ck.cell(r, c).value for c in range(2, 7)] for r in range(38, 43)])
print('Headline:', rp['B10'].value)
# independent check of the fix list from the raw export
import collections as _c
raw = json.load(open('data/raw_export.json'))
fx = _c.defaultdict(lambda: [0, 0.0])
for t_, r_ in zip(truth, raw):
    norm = lambda v: ' '.join(str(v or '').replace('\xa0', ' ').split()).lower()
    if t_['reason'] == 'Unmapped branch': k = norm(r_[2])
    elif t_['reason'] == 'Unmapped product': k = norm(r_[4])
    else: continue
    fx[k][0] += 1; fx[k][1] += t_['amount']
for r in range(26, 34):
    v = ck.cell(r, 2).value
    if not v: continue
    v = ' '.join(v.split()).lower()
    ok = fx[v][0] == ck.cell(r, 4).value and abs(fx[v][1] - ck.cell(r, 5).value) < 1e-6
    bad += 0 if ok else 1
    print(f'fix {v:22s} rows excel {ck.cell(r, 4).value} truth {fx[v][0]} | KES excel {ck.cell(r, 5).value:,.2f} truth {fx[v][1]:,.2f} | {"OK" if ok else "MISMATCH"}')
print('fix list distinct values: excel', sum(1 for r in range(26, 34) if ck.cell(r, 2).value), 'truth', len(fx))
print('Before/after:', [[ck.cell(r, c).value for c in range(2, 6)] for r in range(18, 22)])
print('Truth reasons:', collections.Counter(t['reason'] for t in truth if t['reason']), 'notes', sum(1 for t in truth if t.get('note') and t['status'] == 'Used'))
sys.exit(1 if bad else 0)
