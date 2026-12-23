"""Rebuild mutual-funds/funds.json from the four screener CSV exports.

Usage (from the repo folder):
    python tools/build_funds.py MAIN.csv ANNUAL.csv QUARTERLY.csv MONTHLY.csv "December 2026"

The last argument is the "data as of" label shown on the page.
"""
import sys, re, json, csv

def num(v):
    v = str(v).strip().replace(',', '')
    if v in ('', '-', 'NA', 'N/A', 'nan'):
        return None
    try:
        f = float(v)
        return round(f, 2)
    except ValueError:
        return None

def txt(v):
    v = str(v).strip()
    return None if v in ('', '-', 'nan') else v

def key(s):
    return re.sub(r'[^a-z0-9]', '', str(s).lower())

def read(path):
    with open(path, newline='', encoding='utf-8-sig') as f:
        r = csv.reader(f)
        head = [h.strip() for h in next(r)]
        return head, [row for row in r if row]

def history(path):
    head, rows = read(path)
    periods = head[3:-1]
    out = {}
    for row in rows:
        out[key(row[0])] = [num(v) for v in row[3:3 + len(periods)]]
    return periods, out

main, ann, qtr, mon = sys.argv[1:5]
as_of = sys.argv[5] if len(sys.argv) > 5 else ''

head, rows = read(main)
col = {h: i for i, h in enumerate(head)}
pa, A = history(ann)
pq, Q = history(qtr)
pm, M = history(mon)

NUM = {  # output key: CSV column
    'aum': 'AUM(in Rs. cr)', 'er': 'ExpenseRatio (%)', 'nav': 'NAV',
    'hi52': '52 WeekHigh (NAV)', 'lo52': '52 WeekLow (NAV)',
    'r1m': 'Return (%)1 mo', 'r3m': 'Return (%)3 mo', 'r6m': 'Return (%)6 mo', 'r1y': 'Return (%)1 yr',
    'r2y': 'Return (%)2 yrs', 'r3y': 'Return (%)3 yrs', 'r5y': 'Return (%)5 yrs', 'r10y': 'Return (%)10 yrs',
    'pe': 'PE Ratio', 'pb': 'PB Ratio', 'turn': 'Turnover Ratio (%)', 'stocks': 'No. ofStocks',
    'mcap': 'Avg. Market Cap(in Rs. cr)', 'large': 'Large Cap(%)', 'mid': 'Mid Cap(%)', 'small': 'Small Cap(%)',
    'mat': 'Avg. Maturity(in yrs)', 'dur': 'Mod. Duration(in yrs)', 'ytm': 'Yield To Maturity (%)',
    'alpha': 'Alpha', 'sharpe': 'Sharpe', 'sortino': 'Sortino', 'beta': 'Beta', 'sd': 'Standard Deviation',
}
TXT = {'name': 'Funds', 'mgr': 'Fund Manager', 'type': 'Fund Type', 'since': 'Inception Date',
       'bench': 'Benchmark Index', 'sector': 'Highest Sector', 'exit': 'Exit_load_Remarks'}

funds = []
for row in rows:
    get = lambda c: row[col[c]] if col.get(c) is not None and col[c] < len(row) else ''
    cls = txt(get('classification'))
    if not cls or ' : ' not in cls:  # skips blank rows and the disclaimer lines at the end of the export
        continue
    group, _, cat = cls.partition(' : ')
    f = {'g': group.strip(), 'c': (cat or group).strip()}
    for k, c in TXT.items():
        f[k] = txt(get(c))
    for k, c in NUM.items():
        f[k] = num(get(c))
    k = key(get('Funds'))
    if k in A: f['ann'] = A[k]
    if k in Q: f['qtr'] = Q[k]
    if k in M: f['mon'] = M[k]
    if f.get('c') == 'Long - Short':  # Specialised Investment Funds (SIFs) are left out
        continue
    funds.append({x: y for x, y in f.items() if y is not None})

out = {'asOf': as_of, 'periods': {'ann': pa, 'qtr': pq, 'mon': pm}, 'funds': funds}
with open('mutual-funds/funds.json', 'w', encoding='utf-8') as fh:
    json.dump(out, fh, ensure_ascii=False, separators=(',', ':'))
print(f'Wrote {len(funds)} funds to mutual-funds/funds.json')
