
"""处理校园卡充值与消费，使用前请备份工作簿。"""
import io, json, re, os, sys, datetime
HERE = os.path.dirname(os.path.abspath(__file__))
from openpyxl import load_workbook

COST = os.path.join(HERE, '_一卡通流水.json')
XLSX = os.path.join(os.path.dirname(HERE), '账单合并总表_2023-2026.xlsx')

rows = json.load(io.open(COST, encoding='utf-8'))
cons = [r for r in rows if r['操作类型'] == '消费流水']
rech = [r for r in rows if r['操作类型'] == '工作站帐户存款']
print('消费 %d 笔，充值 %d 笔\n' % (len(cons), len(rech)))

wb = load_workbook(XLSX)
ws = wb['明细总表']
hdr = [c.value for c in ws[1]]
COL = {name: i for i, name in enumerate(hdr)}
print('列索引:', COL)

rech_amount_day = {}
for r in rech:
    d = r['记账时间'][:10]
    try:
        v = abs(float(r['入账']))
    except Exception:
        continue
    rech_amount_day.setdefault(d, []).append(v)

changed = []
for row in ws.iter_rows(min_row=2):
    d = row[0].value
    ds = d.strftime('%Y-%m-%d') if hasattr(d, 'strftime') else str(d)[:10]
    party = str(row[9].value or '').strip()
    dir_ = str(row[5].value or '')

    if party != os.environ.get('CAMPUS_PAYEE', '示例学校'):
        continue
    if dir_ != '支出':
        continue
    if ds not in rech_amount_day:
        continue
    amt = float(row[6].value or 0)

    matched = any(abs(amt - v) < 0.01 or abs(amt - v) < 5 for v in rech_amount_day[ds])
    if not matched:
        continue
    old_dir = row[5].value
    old_cat = row[7].value
    row[5].value = '不计收支'
    row[7].value = '充值转存'
    changed.append((ds, amt, old_dir, old_cat))

print('=== 第 1 步：把 %d 笔充卡改为「不计收支 / 充值转存」 ===' % len(changed))
for ds, amt, od, oc in changed:
    print('  %s  ¥%.2f  %s/%s → 不计收支/充值转存' % (ds, amt, od, oc))

LOC_CAT = [(r'食堂|餐厅', '餐饮'), (r'校医院', '医疗健康')]

def classify(loc):
    for pat, cat in LOC_CAT:
        if re.search(pat, loc):
            return cat
    return '其他'

def clean_loc(loc):
    return re.sub(r'^\d+-', '', loc).strip()

last_row = ws.max_row
added = 0
for r in cons:
    loc_raw = r['消费区域']
    loc = clean_loc(loc_raw)
    cat = classify(loc_raw)
    try:
        amt = abs(float(r['出账']))
    except Exception:
        continue
    ts = r['记账时间']
    ds, hm = ts.split(' ')
    hm = hm if len(hm) == 5 else hm[:5]
    ym = ds[:7]
    yr = int(ds[:4])

    last_row += 1
    vals = {
        '日期': datetime.datetime.strptime(ds, '%Y-%m-%d'),
        '时间': datetime.datetime.strptime(hm, '%H:%M').time(),
        '月份': ym, '年份': yr,
        '渠道': '校园卡',
        '收支': '支出',
        '金额': round(amt, 2),
        '统一分类': cat,
        '原始分类': '消费流水',
        '交易对方': loc[:40],
        '商品说明': ('终端号 ' + r['终端号']) if r.get('终端号') else '校园卡消费',
        '支付账户': '校园卡',
        '状态': '消费成功',
        '交易单号': 'CARD-%s-%s-%s' % (ds.replace('-', ''), hm.replace(':', ''), r['序号']),
        '来源文件': '一卡通流水',
    }
    for name, v in vals.items():
        ws.cell(last_row, COL[name] + 1, v)
    added += 1

print('\n=== 第 2 步：并入 %d 笔消费 ===' % added)
print('  总行数 %d → %d' % (last_row - added, last_row))

wb.save(XLSX)
print('\n已保存：%s' % XLSX)
