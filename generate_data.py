"""Made-up messy sales export for the self-cleaning monthly report.

A wholesale distributor with five depots exports two months of sales from an old
accounting system. The export is messy on purpose. Every row also gets a known
correct answer ("truth") so the workbook can be checked line by line.
No real company, brand or customer is used.  Run: python3 generate_data.py
"""
import csv, json, random
from datetime import date, timedelta

random.seed(77)
OUT = 'data/'
MONTHS = [(2026, 10), (2026, 11)]

BRANCHES = {'Nairobi': ['Nairobi', 'Nbi', 'Nairobi HQ'], 'Mombasa': ['Mombasa', 'Msa', 'Mombasa Depot'],
            'Kisumu': ['Kisumu', 'Ksm', 'Kisumu Depot'], 'Nakuru': ['Nakuru', 'Nkr', 'Nakuru Depot'],
            'Eldoret': ['Eldoret', 'Eld', 'Eldoret Depot']}
BR_W = {'Nairobi': 0.38, 'Mombasa': 0.24, 'Kisumu': 0.14, 'Nakuru': 0.13, 'Eldoret': 0.11}
BR_UNMAPPED = ['Nairobi Westlands', 'Kisumu Dock']

CUSTOMERS = ['Mama Njeri Stores', 'Baraka Supermarket', 'Tumaini Wholesalers', 'Jua Kali Traders', 'Safari Hotel Supplies',
             'Lakeview Mini Mart', 'Mwangaza Retail', 'Pwani Fresh Foods', 'Kilimani Corner Shop', 'Highland Cash and Carry',
             'Umoja General Store', 'Sunrise Cafe', 'Zawadi Kiosk', 'Rift Valley Grocers', 'Nyota Bakery', 'Amani Pharmacy',
             'Savannah Lodge', 'Kibera Traders Cooperative', 'Delta Catering', 'Imani School Canteen']
CU_W = [1.6, 3.0, 2.6, 1.2, 1.8, 1.4, 1.5, 1.7, 0.9, 2.8, 1.1, 0.8, 0.7, 1.5, 1.0, 0.8, 1.3, 0.9, 1.0, 0.8]

# name, category, unit price (KES), typical carton count
PRODUCTS = [('Maize flour 2kg', 'Staples', 170, 30), ('Wheat flour 2kg', 'Staples', 185, 20), ('Rice 5kg', 'Staples', 780, 8),
            ('Sugar 1kg', 'Staples', 170, 30), ('Cooking oil 5L', 'Staples', 1350, 6), ('Tea leaves 500g', 'Beverages', 320, 20),
            ('Instant coffee 200g', 'Beverages', 640, 8), ('Bottled water 500ml carton', 'Beverages', 480, 25),
            ('Soda 500ml crate', 'Beverages', 1200, 10), ('Juice 1L carton', 'Beverages', 1500, 8),
            ('Laundry soap carton', 'Household', 1100, 6), ('Dish soap 5L', 'Household', 950, 5), ('Toilet paper 10 pack', 'Household', 520, 15),
            ('Bath soap carton', 'Personal care', 2400, 4), ('Toothpaste carton', 'Personal care', 2600, 3),
            ('Biscuits carton', 'Snacks', 1800, 6), ('Crisps carton', 'Snacks', 1500, 6)]
PR_W = [3.0, 1.6, 1.6, 2.8, 1.8, 1.6, 0.8, 2.4, 2.0, 1.2, 1.2, 0.9, 1.4, 0.8, 0.7, 1.3, 1.2]
PR_UNMAPPED = {'Sugar 1kg': 'Sugar 1 kilo', 'Cooking oil 5L': 'Cooking oil 5 Ltr', 'Maize flour 2kg': 'Maize flour 2 kilo'}   # spellings not in the lookup table

PAYMENTS = {'M-Pesa': ['M-Pesa', 'MPESA', 'Mpesa'], 'Cash': ['Cash', 'CASH'], 'Bank transfer': ['Bank transfer', 'Bank Trf', 'EFT'],
            'Cheque': ['Cheque', 'Check'], 'Credit account': ['Credit', 'On account', 'Credit account']}
PAY_W = {'M-Pesa': 0.42, 'Cash': 0.14, 'Bank transfer': 0.2, 'Cheque': 0.06, 'Credit account': 0.18}


def cust_variants(name):
    v = [name, name + ' Ltd', name.upper()]
    if name.endswith('s'): v.append(name[:-1])
    elif ' ' in name: v.append(name.replace('Supermarket', 'Supermkt').replace('Cooperative', 'Coop'))
    return list(dict.fromkeys(v))


def prod_variants(name):
    v = [name, name.upper(), name.replace('kg', ' KG').replace('ml', ' ML')]
    v.append(name.replace('flour', 'flr').replace('carton', 'ctn').replace('cooking', 'Cooking'))
    return list(dict.fromkeys(v))


def typo(name):                                       # a spelling nobody has mapped yet
    i = random.randrange(3, len(name) - 2)
    return name[:i] + name[i + 1:]


# lookup tables (what the workbook knows)
def uniq(items):
    seen, out = set(), []
    for it in items:
        k = it[0].lower()
        if k not in seen: seen.add(k); out.append(it)
    return out
L_BR = [(v, std) for std, vs in BRANCHES.items() for v in vs]
L_CU = [(v, std) for std in CUSTOMERS for v in cust_variants(std)]
L_PR = [(v, std, cat) for std, cat, *_ in PRODUCTS for v in prod_variants(std)]
L_PAY = [(v, std) for std, vs in PAYMENTS.items() for v in vs]
L_BR, L_CU, L_PR, L_PAY = uniq(L_BR), uniq(L_CU), uniq(L_PR), uniq(L_PAY)
cat = {p[0]: p[1] for p in PRODUCTS}; price = {p[0]: p[2] for p in PRODUCTS}; typ = {p[0]: p[3] for p in PRODUCTS}


def wchoice(items, weights): return random.choices(items, weights)[0]
def spaced(s):
    r = random.random()
    return s + ' ' if r < 0.03 else ' ' + s if r < 0.05 else s.replace(' ', '  ', 1) if r < 0.07 and ' ' in s else s


def pad_case(s):
    r = random.random()
    return s.upper() if r < 0.10 else s.lower() if r < 0.14 else s


rows, truth = [], []                                   # raw (typed) and expected clean
inv_no, cn_no = 10000, 5000
days = []
for y, m in MONTHS:
    d = date(y, m, 1)
    while d.month == m:
        if d.weekday() != 6: days.append(d)            # no trading on Sundays
        d += timedelta(days=1)

def month_boost(d): return 1.0 if d.month == 10 else 1.12
lines = []
for d in days:
    for _ in range(int(random.gauss(22, 4) * month_boost(d) * (1.25 if d.day >= 25 else 1.0) / 1.05)):
        inv_no += 1
        br = wchoice(list(BR_W), list(BR_W.values())); cu = wchoice(CUSTOMERS, CU_W); pay = wchoice(list(PAY_W), list(PAY_W.values()))
        disc = random.choice([0, 0, 0.02, 0.03, 0.05]) if cu in ('Baraka Supermarket', 'Highland Cash and Carry', 'Tumaini Wholesalers') else 0
        chosen = []
        while len(chosen) < random.choice([1, 1, 2, 2, 3, 4]):
            p = wchoice([x[0] for x in PRODUCTS], PR_W)
            if p not in chosen: chosen.append(p)
        for p in chosen:
            q = max(1, int(random.gauss(typ[p], typ[p] * 0.35)))
            lines.append(dict(d=d, inv=f'INV-{inv_no}', br=br, cu=cu, p=p, q=q, amt=round(q * price[p] * (1 - disc), 2), pay=pay))
# credit notes (returns): negative lines linked to a real product
for _ in range(34):
    base = random.choice(lines); cn_no += 1
    q = max(1, int(base['q'] * random.uniform(0.15, 0.6)))
    lines.append(dict(d=min(max(days), base['d'] + timedelta(days=random.randint(1, 6))), inv=f'CN-{cn_no}', br=base['br'], cu=base['cu'],
                      p=base['p'], q=-q, amt=-round(q * price[base['p']], 2), pay='Credit account'))
lines.sort(key=lambda l: (l['d'], l['inv']))

mon = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
def raw_date(d):
    r = random.random()
    if r < 0.62: return ('D', d.isoformat())
    if r < 0.76: return d.isoformat()
    if r < 0.90: return d.strftime('%d/%m/%Y')
    return f'{d.day:02d}-{mon[d.month - 1]}-{d.year}'
def raw_qty(q):
    r = random.random()
    if r < 0.92: return q
    if r < 0.96: return f'{q} pcs'
    return str(q)
def raw_amt(a):
    r = random.random()
    if r < 0.70: return a
    if r < 0.84: return f'KES {a:,.2f}'
    if r < 0.96: return f'{a:,.0f}' if a == int(a) else f'{a:,.2f}'
    return f'Ksh {a:.2f}'

def make_row(l):
    exp = dict(date=l['d'].isoformat(), invoice=l['inv'], branch=l['br'], customer=l['cu'], product=l['p'], category=cat[l['p']],
               qty=l['q'], amount=l['amt'], payment=l['pay'], type='Return' if l['amt'] < 0 else 'Sale', status='Used', reason='')
    br_raw = random.choice(BRANCHES[l['br']]); cu_raw = random.choice(cust_variants(l['cu']))
    pr_raw = random.choice(prod_variants(l['p'])); pay_raw = random.choice(PAYMENTS[l['pay']])
    date_raw = raw_date(l['d']); inv_raw = l['inv']; qty_raw = raw_qty(l['q']); amt_raw = raw_amt(l['amt'])
    r = random.random()
    if r < 0.004:                                   # branch spelling the lookup does not know
        br_raw = random.choice(BR_UNMAPPED); exp['reason'] = 'Unmapped branch'
    elif r < 0.016 and l['p'] in PR_UNMAPPED:           # product spelling the lookup does not know
        pr_raw = PR_UNMAPPED[l['p']]; exp['reason'] = 'Unmapped product'
    if random.random() < 0.035:                     # customer typo: kept, but flagged as a new name
        cu_raw = typo(cu_raw); exp['customer'] = ' '.join(cu_raw.split()).title(); exp['note'] = 'New customer name'
    r = random.random()
    if r < 0.006: date_raw = None; exp['reason'] = 'Bad date'
    elif r < 0.010: date_raw = 'N/A'; exp['reason'] = 'Bad date'
    elif r < 0.013: date_raw = '31/11/2026'; exp['reason'] = 'Bad date'          # no such day
    if random.random() < 0.012 and not exp['reason']:
        amt_raw = random.choice([None, '-']); exp['reason'] = 'Missing amount'
    if random.random() < 0.03: inv_raw = inv_raw.lower()
    if random.random() < 0.03: inv_raw = inv_raw + ' '
    raw = [date_raw, inv_raw, pad_case(spaced(br_raw)), spaced(cu_raw), spaced(pr_raw), qty_raw, amt_raw, spaced(pay_raw)]
    if exp['reason']: exp['status'] = 'Excluded: ' + exp['reason']
    return raw, exp

queue = []
def flush(force=False):
    for item in list(queue):
        if force or len(rows) >= item[0]:
            rows.append(item[1]); truth.append(item[2]); queue.remove(item)
for l in lines:
    raw, exp = make_row(l); rows.append(raw); truth.append(exp)
    if random.random() < 0.035 and not exp['reason']:           # same line exported twice
        copy = list(raw)
        if random.random() < 0.4:                                # ...but written a different way
            copy[1] = raw[1].strip().lower() + ' '
            copy[6] = f'KES {l["amt"]:,.2f}'
        dup = dict(exp); dup['status'] = 'Excluded: Duplicate'; dup['reason'] = 'Duplicate'
        queue.append((len(rows) + random.randint(1, 30), copy, dup))
    flush()
flush(True)

# the generator never lets two kept rows be identical by chance, so duplicates are only the planted ones
json.dump(rows, open(OUT + 'raw_export.json', 'w'))
json.dump(truth, open(OUT + 'truth.json', 'w'))
for name, head, data in (('lookup_branch.csv', ['AsExported', 'Standard'], L_BR), ('lookup_customer.csv', ['AsExported', 'Standard'], L_CU),
                          ('lookup_product.csv', ['AsExported', 'Standard', 'Category'], L_PR), ('lookup_payment.csv', ['AsExported', 'Standard'], L_PAY)):
    with open(OUT + name, 'w', newline='') as fh:
        w = csv.writer(fh); w.writerow(head); w.writerows(data)
used = [t for t in truth if t['status'] == 'Used']
import collections
print(len(rows), 'raw rows;', len(used), 'to be used;', collections.Counter(t['reason'] for t in truth if t['reason']))
