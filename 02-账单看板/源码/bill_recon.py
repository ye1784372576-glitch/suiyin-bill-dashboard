
"""用标准库读取微信支付账单 xlsx，做结构侦察。"""
import zipfile, re, sys, os, glob
import xml.etree.ElementTree as ET

NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'

def col_idx(ref):
    m = re.match(r'([A-Z]+)', ref)
    if not m:
        return 0
    s = m.group(1)
    n = 0
    for ch in s:
        n = n * 26 + (ord(ch) - 64)
    return n - 1

def read_xlsx(path):
    z = zipfile.ZipFile(path)

    shared = []
    if 'xl/sharedStrings.xml' in z.namelist():
        root = ET.fromstring(z.read('xl/sharedStrings.xml').decode('utf-8'))
        for si in root.findall(NS + 'si'):
            shared.append(''.join(t.text or '' for t in si.iter(NS + 't')))

    sheets = [n for n in z.namelist() if re.match(r'xl/worksheets/sheet\d+\.xml$', n)]
    sheets.sort()
    rows = []
    for sn in sheets[:1]:
        root = ET.fromstring(z.read(sn).decode('utf-8'))
        for row in root.iter(NS + 'row'):
            cells = {}
            for c in row.findall(NS + 'c'):
                r = c.get('r') or ''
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
                cells[col_idx(r)] = val
            if cells:
                width = max(cells) + 1
                rows.append([cells.get(i, '') for i in range(width)])
    return rows

for path in sys.argv[1:]:
    print('=' * 70)
    print(os.path.basename(path))
    rows = read_xlsx(path)
    print('总行数:', len(rows))

    hdr = None
    for i, r in enumerate(rows):
        if any('交易时间' in str(c) for c in r):
            hdr = i
            break
    if hdr is None:
        for r in rows[:20]:
            print('  ', r)
        continue
    print('表头行#', hdr, ':', rows[hdr])
    data = [r for r in rows[hdr + 1:] if len(r) > 1 and re.match(r'\d{4}-\d{2}-\d{2}', str(r[0]))]
    print('数据行:', len(data))
    if data:
        print('首行:', data[0][:8])
        print('末行:', data[-1][:8])

        idx = None
        for j, c in enumerate(rows[hdr]):
            if str(c).replace(' ', '') in ('收/支', '收支'):
                idx = j
        amt = None
        for j, c in enumerate(rows[hdr]):
            if '金额' in str(c):
                amt = j
        print('收支列:', idx, '金额列:', amt)
        if idx is not None and amt is not None:
            inc = exp = oth = 0.0
            cnt = {'收入': 0, '支出': 0, '其他': 0}
            for r in data:
                try:
                    a = float(str(r[amt]).replace('¥', '').replace(',', '').strip())
                except Exception:
                    continue
                k = str(r[idx]).strip()
                if '收入' in k:
                    inc += a; cnt['收入'] += 1
                elif '支出' in k:
                    exp += a; cnt['支出'] += 1
                else:
                    oth += a; cnt['其他'] += 1
            print('收入合计: %.2f (%d笔)' % (inc, cnt['收入']))
            print('支出合计: %.2f (%d笔)' % (exp, cnt['支出']))
            print('不计收支: %.2f (%d笔)' % (oth, cnt['其他']))
