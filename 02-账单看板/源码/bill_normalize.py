
"""微信支付账单 xlsx -> 归一化 CSV + 汇总统计（标准库实现）"""
import zipfile, re, os, glob, csv, datetime
import xml.etree.ElementTree as ET

NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
_HERE = os.path.dirname(os.path.abspath(__file__))
_TOP  = os.path.dirname(os.path.dirname(_HERE))
BASE = os.path.join(_TOP, '01-原始账单')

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
            t = c.get('t')
            v = c.find(NS + 'v')
            isel = c.find(NS + 'is')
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

def serial_to_dt(s):
    try:
        f = float(s)
    except Exception:
        return None
    if f < 1000:
        return None
    return datetime.datetime(1899, 12, 30) + datetime.timedelta(days=f)

def num(s):
    try:
        return float(str(s).replace('¥', '').replace(',', '').strip())
    except Exception:
        return 0.0

records = []
seen = set()
files = sorted(glob.glob(os.path.join(BASE, '*.xlsx')))
for f in files:
    rows = read_xlsx(f)
    hdr = None
    for i, r in enumerate(rows):
        if any('交易时间' in str(c) for c in r):
            hdr = i
            break
    if hdr is None:
        print('!! 无表头:', f)
        continue
    header = rows[hdr]
    H = {str(c).strip(): j for j, c in enumerate(header)}
    ci = lambda name, d=None: H.get(name, d)
    for r in rows[hdr + 1:]:
        dt = serial_to_dt(r[0]) if r else None
        if dt is None:
            continue
        g = lambda name: (r[ci(name)] if ci(name) is not None and ci(name) < len(r) else '')
        rec = {
            '时间': dt.strftime('%Y-%m-%d %H:%M:%S'),
            '日期': dt.strftime('%Y-%m-%d'),
            '月份': dt.strftime('%Y-%m'),
            '年份': dt.strftime('%Y'),
            '交易类型': g('交易类型'),
            '交易对方': g('交易对方'),
            '商品': g('商品'),
            '收支': g('收/支'),
            '金额': num(g('金额(元)')),
            '支付方式': g('支付方式'),
            '状态': g('当前状态'),
            '单号': g('交易单号'),
            '来源文件': os.path.basename(f),
        }
        key = rec['单号'] or (rec['时间'] + str(rec['金额']) + rec['交易对方'])
        if key in seen:
            continue
        seen.add(key)
        records.append(rec)

records.sort(key=lambda x: x['时间'])
print('去重后总笔数:', len(records))
print('时间跨度:', records[0]['时间'], '→', records[-1]['时间'], '\n')

print('%-6s %8s %12s %12s %6s' % ('年份', '笔数', '收入', '支出', '净额'))
for y in sorted({r['年份'] for r in records}):
    sub = [r for r in records if r['年份'] == y]
    inc = sum(r['金额'] for r in sub if '收入' in r['收支'])
    exp = sum(r['金额'] for r in sub if '支出' in r['收支'])
    print('%-6s %8d %12.2f %12.2f %10.2f' % (y, len(sub), inc, exp, inc - exp))

inc = sum(r['金额'] for r in records if '收入' in r['收支'])
exp = sum(r['金额'] for r in records if '支出' in r['收支'])
print('\n合计: 收入 %.2f  支出 %.2f  净额 %.2f' % (inc, exp, inc - exp))

from collections import defaultdict, Counter
agg = defaultdict(lambda: [0, 0.0])
for r in records:
    if '支出' in r['收支']:
        k = r['交易对方'] or '(空)'
        agg[k][0] += 1
        agg[k][1] += r['金额']
top = sorted(agg.items(), key=lambda x: -x[1][1])[:15]
print('\n支出 TOP15 交易对方:')
for k, (c, a) in top:
    print('  %-30s %4d笔 %10.2f' % (k[:30], c, a))

tc = Counter()
for r in records:
    tc[r['交易类型']] += 1
print('\n交易类型分布:')
for k, v in tc.most_common():
    print('  %-24s %d' % (k, v))

out = os.path.join(_HERE, '_归一化_微信账单_2023-2026.csv')
with open(out, 'w', newline='', encoding='utf-8-sig') as fh:
    w = csv.DictWriter(fh, fieldnames=list(records[0].keys()))
    w.writeheader()
    w.writerows(records)
print('\n已导出:', out)
