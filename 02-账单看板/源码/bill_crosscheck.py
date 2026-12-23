
"""三方账单交叉核对：微信官方 xlsx / 记账App xls / 记账App CSV"""
import sys, os, glob, re, csv, zipfile, datetime
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict

_HERE = os.path.dirname(os.path.abspath(__file__))
_TOP  = os.path.dirname(os.path.dirname(_HERE))
sys.path.insert(0, os.path.join(_HERE, 'pylib'))
import xlrd

BASE = os.path.join(_TOP, '01-原始账单')
NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
EPOCH = datetime.datetime(1899, 12, 30)

def col_idx(ref):
    m = re.match(r'([A-Z]+)', ref or '')
    if not m:
        return 0
    n = 0
    for ch in m.group(1):
        n = n * 26 + (ord(ch) - 64)
    return n - 1

def read_xlsx(path):
    z = zipfile.ZipFile(path)
    shared = []
    if 'xl/sharedStrings.xml' in z.namelist():
        root = ET.fromstring(z.read('xl/sharedStrings.xml').decode('utf-8'))
        for si in root.findall(NS + 'si'):
            shared.append(''.join(t.text or '' for t in si.iter(NS + 't')))
    sheets = sorted(n for n in z.namelist() if re.match(r'xl/worksheets/sheet\d+\.xml$', n))
    rows = []
    root = ET.fromstring(z.read(sheets[0]).decode('utf-8'))
    for row in root.iter(NS + 'row'):
        cells = {}
        for c in row.findall(NS + 'c'):
            t = c.get('t'); v = c.find(NS + 'v'); isel = c.find(NS + 'is')
            if t == 'inlineStr' and isel is not None:
                val = ''.join(x.text or '' for x in isel.iter(NS + 't'))
            elif v is None:
                val = ''
            elif t == 's':
                try:
                    val = shared[int(v.text)]
                except Exception:
                    val = ''
            else:
                val = v.text or ''
            cells[col_idx(c.get('r'))] = val
        if cells:
            rows.append([cells.get(i, '') for i in range(max(cells) + 1)])
    return rows

def num(s):
    try:
        return float(str(s).replace('¥', '').replace(',', '').strip())
    except Exception:
        return 0.0

wx = []
for f in sorted(glob.glob(os.path.join(BASE, '*.xlsx'))):
    rows = read_xlsx(f)
    hdr = next(i for i, r in enumerate(rows) if any('交易时间' in str(c) for c in r))
    H = {str(c).strip(): j for j, c in enumerate(rows[hdr])}
    for r in rows[hdr + 1:]:
        if not r:
            continue
        try:
            dt = EPOCH + datetime.timedelta(days=float(r[0]))
        except Exception:
            continue
        g = lambda k: (r[H[k]] if k in H and H[k] < len(r) else '')
        wx.append(dict(src='微信官方', dt=dt, dir=g('收/支'), amt=num(g('金额(元)')),
                       typ=g('交易类型'), party=g('交易对方'), item=g('商品'),
                       acct=g('支付方式'), status=g('当前状态'), tid=g('交易单号'),
                       file=os.path.basename(f)))

bk = []
wb = xlrd.open_workbook(os.path.join(BASE, '微信账单.xls'))
sh = wb.sheet_by_index(0)
for r in range(1, sh.nrows):
    v = sh.cell_value(r, 0)
    if isinstance(v, (int, float)) and v > 1000:
        bk.append(dict(src='记账App-xls', dt=EPOCH + datetime.timedelta(days=v),
                       dir=sh.cell_value(r, 1), amt=num(sh.cell_value(r, 2)),
                       typ=sh.cell_value(r, 4), party=str(sh.cell_value(r, 5)),
                       item=str(sh.cell_value(r, 5)), acct=sh.cell_value(r, 7),
                       tid='', file='微信账单.xls'))

cb = []
for f in sorted(glob.glob(os.path.join(BASE, 'cashbook_record_*.csv'))):
    raw = open(f, 'rb').read().decode('gbk', errors='replace')
    lines = raw.splitlines()
    hi = next(i for i, l in enumerate(lines) if l.startswith('记录时间'))
    rd = csv.DictReader(lines[hi:])
    for row in rd:
        t = (row.get('记录时间') or '').strip()
        try:
            dt = datetime.datetime.strptime(t, '%Y-%m-%d %H:%M:%S')
        except Exception:
            continue
        cb.append(dict(src='记账App-CSV', dt=dt, dir=(row.get('收支类型') or '').strip(),
                       amt=num(row.get('金额')), typ=(row.get('分类') or '').strip(),
                       party=(row.get('备注') or '').strip(), item='',
                       acct=(row.get('账户') or '').strip(), tid='', file=os.path.basename(f)))

print('=== 原始规模 ===')
for name, ds in (('微信官方xlsx', wx), ('记账App xls', bk), ('记账App CSV', cb)):
    inc = sum(d['amt'] for d in ds if '收入' in d['dir'])
    exp = sum(d['amt'] for d in ds if '支出' in d['dir'])
    oth = sum(d['amt'] for d in ds if '收入' not in d['dir'] and '支出' not in d['dir'])
    print('%-14s %5d笔  %s → %s  收%10.2f 支%10.2f 其他%7.2f' % (
        name, len(ds), min(d['dt'] for d in ds).strftime('%Y-%m-%d'),
        max(d['dt'] for d in ds).strftime('%Y-%m-%d'), inc, exp, oth))

def key(d):
    return (d['dt'].strftime('%Y-%m-%d %H:%M'), round(d['amt'], 2),
            '支' if '支出' in d['dir'] else ('收' if '收入' in d['dir'] else '?'))

def match(a, b, label):
    ka = Counter(key(d) for d in a)
    kb = Counter(key(d) for d in b)
    hit = sum(min(ka[k], kb[k]) for k in ka)
    only_a = sum(max(0, ka[k] - kb[k]) for k in ka)
    only_b = sum(max(0, kb[k] - ka[k]) for k in kb)
    print('\n--- %s ---' % label)
    print('  %-16s %d 笔' % ('A', len(a)))
    print('  %-16s %d 笔' % ('B', len(b)))
    print('  匹配 %d 笔 (%.1f%%)  仅A %d  仅B %d' % (hit, 100.0 * hit / max(len(a), 1), only_a, only_b))
    return ka, kb

print('\n=== 交叉核对（时间到分钟 + 金额 + 收支方向）===')
match(wx, bk, '微信官方 vs 记账App xls')
match(bk, cb, '记账App xls vs 记账App CSV')
match(wx, cb, '微信官方 vs 记账App CSV')

files = sorted({d['file'] for d in cb})
c1 = [d for d in cb if d['file'] in files[:1]]
c2 = [d for d in cb if d['file'] in files[1:2]]
match(c1, c2, 'cashbook 两份之间')

ka, kb = Counter(key(d) for d in wx), Counter(key(d) for d in bk)
print('\n=== 仅存在于 记账App xls 的样本（前10）===')
n = 0
for d in bk:
    k = key(d)
    if kb[k] > ka[k]:
        kb[k] -= 1
        print('  ', d['dt'].strftime('%Y-%m-%d %H:%M'), d['dir'], d['amt'], d['typ'], '|', d['party'][:28])
        n += 1
        if n >= 10:
            break

print('\n=== 仅存在于 微信官方 的样本（前10）===')
ka, kb = Counter(key(d) for d in wx), Counter(key(d) for d in bk)
n = 0
for d in wx:
    k = key(d)
    if ka[k] > kb[k]:
        ka[k] -= 1
        print('  ', d['dt'].strftime('%Y-%m-%d %H:%M'), d['dir'], d['amt'], d['typ'], '|', d['party'][:28])
        n += 1
        if n >= 10:
            break
