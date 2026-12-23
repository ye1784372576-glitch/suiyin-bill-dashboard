
"""生成《账单合并总表》多工作表 xlsx"""
import sys, os, re, csv, zipfile, datetime, glob, json, hashlib
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict, OrderedDict

_HERE = os.path.dirname(os.path.abspath(__file__))
_TOP  = os.path.dirname(os.path.dirname(_HERE))
sys.path.insert(0, os.path.join(_HERE, 'pylib'))
import xlrd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.join(_TOP, '01-原始账单')
OUT  = os.path.join(os.path.dirname(_HERE), '账单合并总表_2023-2026.xlsx')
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

wx_raw, dup_tid = [], []
seen_tid = set()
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
        tid = g('交易单号')
        rec = dict(渠道='微信', dt=dt,
                   方向='支出' if '支出' in g('收/支') else ('收入' if '收入' in g('收/支') else '不计收支'),
                   金额=num(g('金额(元)')), 原始分类=g('交易类型'), 交易对方=g('交易对方'),
                   说明=g('商品'), 账户=g('支付方式'), 状态=g('当前状态'),
                   单号=tid, 文件=os.path.basename(f))
        if tid and tid in seen_tid:
            dup_tid.append(rec)
            continue
        if tid:
            seen_tid.add(tid)
        wx_raw.append(rec)

ali_raw = []
seen_ali = set()
for f in sorted(glob.glob(os.path.join(BASE, 'cashbook_record_*.csv'))):
    raw = open(f, 'rb').read().decode('gbk', errors='replace').splitlines()
    hi = next(i for i, l in enumerate(raw) if l.startswith('记录时间'))
    for row in csv.DictReader(raw[hi:]):
        t = (row.get('记录时间') or '').strip()
        try:
            dt = datetime.datetime.strptime(t, '%Y-%m-%d %H:%M:%S')
        except Exception:
            continue
        d = (row.get('收支类型') or '').strip()
        rec = dict(渠道='支付宝', 子源='记账App同步', dt=dt, 方向=d if d in ('收入', '支出') else '不计收支',
                   金额=num(row.get('金额')), 原始分类=(row.get('分类') or '').strip(),
                   交易对方=(row.get('备注') or '').strip(), 说明='',
                   账户=(row.get('账户') or '').strip(), 状态=(row.get('来源') or '').strip(),
                   单号='', 文件=os.path.basename(f))
        k = (rec['dt'], round(rec['金额'], 2), rec['方向'], rec['交易对方'])
        if k in seen_ali:
            continue
        seen_ali.add(k)
        ali_raw.append(rec)

synced, ali_raw = ali_raw, []
seen_ali.clear()
off_n = 0
for f in sorted(glob.glob(os.path.join(BASE, '支付宝交易明细*.csv'))):
    raw = open(f, 'rb').read().decode('gbk', errors='replace').splitlines()
    hi = next(i for i, l in enumerate(raw) if l.startswith('交易时间'))
    for row in csv.DictReader(raw[hi:]):
        row = {k.strip(): (v or '').strip() for k, v in row.items() if k}
        t = row.get('交易时间', '')
        try:
            dt = datetime.datetime.strptime(t, '%Y-%m-%d %H:%M:%S')
        except Exception:
            continue
        d = row.get('收/支', '')
        rec = dict(渠道='支付宝', 子源='支付宝官方回单', dt=dt,
                   方向=d if d in ('收入', '支出') else '不计收支',
                   金额=num(row.get('金额')), 原始分类=row.get('交易分类', ''),
                   交易对方=row.get('交易对方', ''), 说明=row.get('商品说明', ''),
                   账户=row.get('收/付款方式', ''), 状态=row.get('交易状态', ''),
                   单号=row.get('交易订单号', '').strip(), 文件=os.path.basename(f))
        k = (rec['dt'], round(rec['金额'], 2), rec['方向'], rec['交易对方'])
        if k in seen_ali:
            continue
        seen_ali.add(k)
        ali_raw.append(rec)
        off_n += 1
first_official = min((rec['dt'] for rec in ali_raw), default=datetime.datetime.max)
ali_raw.extend(rec for rec in synced if rec['dt'] < first_official)

book_raw = []
wb = xlrd.open_workbook(os.path.join(BASE, '微信账单.xls'))
sh = wb.sheet_by_index(0)
for r in range(1, sh.nrows):
    v = sh.cell_value(r, 0)
    if isinstance(v, (int, float)) and v > 1000:
        d = sh.cell_value(r, 1)
        book_raw.append(dict(dt=EPOCH + datetime.timedelta(days=v),
                             方向='支出' if '支出' in d else ('收入' if '收入' in d else '不计收支'),
                             金额=num(sh.cell_value(r, 2)), 原始分类=sh.cell_value(r, 4),
                             说明=str(sh.cell_value(r, 5))))

BOC_PDF = os.path.join(BASE, '中行流水.pdf')
bank_extra = []

def _boc_rows(path):
    """解析中行流水 PDF（逐词按坐标聚行，再按列切片）"""
    try:
        import pymupdf
    except ImportError as exc:
        raise RuntimeError('重建银行流水需要 PyMuPDF，请先运行 python -m pip install PyMuPDF') from exc
    doc = pymupdf.open(path)
    recs = []
    for pg in doc:
        lines = {}
        for x0, y0, x1, y1, txt, b, l, n in pg.get_text('words'):
            lines.setdefault(round(y0 / 3), []).append((x0, txt))
        cur = None
        for y in sorted(lines):
            cells = sorted(lines[y])
            if cells and re.match(r'^\d{4}-\d{2}-\d{2}$', cells[0][1]) and len(cells) > 4:
                if cur:
                    recs.append(cur)
                cur = cells
        if cur:
            recs.append(cur)

    def col(rows, lo, hi):
        return ''.join(t for x, t in rows if lo <= x < hi).strip()

    out = []
    for c in recs:
        d = col(c, 40, 100); t = col(c, 100, 165)
        a = num(col(c, 225, 290)); memo = col(c, 505, 585)
        name = col(c, 340, 400)
        if not d or not a:
            continue
        out.append(dict(d=d, t=t, amt=abs(a), memo=memo, name=name))
    return out

if os.path.exists(BOC_PDF):
    exist_key = set((r['dt'].strftime('%Y-%m-%d'), round(r['金额'], 2))
                    for r in wx_raw + ali_raw)
    for b in _boc_rows(BOC_PDF):
        if b['amt'] == 0:
            continue
        if (b['d'], round(b['amt'], 2)) in exist_key:
            continue
        try:
            dt = datetime.datetime.strptime(b['d'] + ' ' + (b['t'] or '00:00:00'),
                                            '%Y-%m-%d %H:%M:%S')
        except Exception:
            dt = datetime.datetime.strptime(b['d'], '%Y-%m-%d')

        memo = b['memo']
        party = memo
        party = re.sub(r'^付费通[（(][^)）]*[)）]-\s*', '', party)
        party = re.sub(r'^网银在线-', '', party)
        party = re.sub(r'业务网银在线.*$', '', party)
        party = party.strip(' -/') or memo








        if re.search(r'自助存款|自助取款|提现|转账|银联入账|代理付款|基金赎回', memo + ' ' + b.get('name','')):
            continue
        bank_extra.append(dict(渠道='中行卡', 子源='银行直连', dt=dt, 方向='支出',
                               金额=b['amt'], 原始分类='商户消费', 交易对方=party,
                               说明=memo, 账户='中行储蓄卡', 状态='交易成功',
                               单号='', 文件=os.path.basename(BOC_PDF)))
    print('银行直连补录 %d 笔（微信/支付宝里没有的）' % len(bank_extra))

RCB_PDF = os.path.join(BASE, '农商行流水.pdf')
RCB_NEUTRAL = ('现金存款', '现存', '柜面', '其他代理业务资金', '退餐费', '结息')
rcb_extra = []

def _rcb_rows(path):
    try:
        import pymupdf
    except ImportError as exc:
        raise RuntimeError('重建银行流水需要 PyMuPDF，请先运行 python -m pip install PyMuPDF') from exc
    doc = pymupdf.open(path)

    def col(cells, lo, hi):
        return ''.join(t for x, t in cells if lo <= x < hi).strip()

    recs = []
    for pg in doc:
        lines = {}
        for x0, y0, x1, y1, txt, b, l, n in pg.get_text('words'):
            lines.setdefault(round(y0 / 3), []).append((round(x0), txt))
        cur = None
        for y in sorted(lines):
            cells = sorted(lines[y])
            if re.match(r'^\d{4}-\d{2}-\d{2}$', col(cells, 30, 75)):
                if cur:
                    recs.append(cur)
                cur = cells
        if cur:
            recs.append(cur)

    out = []
    for c in recs:
        summary = col(c, 105, 180)
        amt = col(c, 140, 180)
        m = re.match(r'^(.*?)(-?[\d,]+\.\d{2})$', summary)
        if m and not amt:
            amt = m.group(2)
        try:
            a = float(amt.replace(',', ''))
        except Exception:
            continue
        out.append(dict(date=col(c, 30, 75), summ=re.sub(r'-?[\d,]+\.\d{2}$', '', summary).strip(),
                        amt=round(abs(a), 2), dir='支出' if a < 0 else '收入',
                        oname=col(c, 285, 392), memo=col(c, 450, 520)))
    return out

if os.path.exists(RCB_PDF):
    exist_key = set((r['dt'].strftime('%Y-%m-%d'), round(r['金额'], 2))
                    for r in wx_raw + ali_raw + bank_extra)
    miss = [x for x in _rcb_rows(RCB_PDF)
            if (x['date'], x['amt']) not in exist_key and x['amt'] > 0]

    incs = [x for x in miss if x['dir'] == '收入']
    exps = [x for x in miss if x['dir'] == '支出']
    dropped = set()
    for i in incs:
        for e in exps:
            if id(e) in dropped:
                continue
            if abs(i['amt'] - e['amt']) < 0.005 and i['oname'] and i['oname'] == e['oname']:
                dropped.add(id(i)); dropped.add(id(e)); break
    n_pair = len(dropped) // 2
    for x in miss:
        if id(x) in dropped:
            continue
        text = x['oname'] + x['memo'] + x['summ']
        if x['dir'] == '收入' and any(k in text for k in RCB_NEUTRAL):
            direction = '不计收支'
        else:
            direction = x['dir']
        try:
            dt = datetime.datetime.strptime(x['date'], '%Y-%m-%d')
        except Exception:
            continue
        party = x['oname'] or x['summ'] or '(农商行)'
        rcb_extra.append(dict(渠道='农商行卡', 子源='银联直刷', dt=dt, 方向=direction,
                              金额=x['amt'], 原始分类='银联', 交易对方=party[:40],
                              说明=(x['memo'] or x['summ'])[:60], 账户='农商行卡',
                              状态='交易成功', 单号='', 文件=os.path.basename(RCB_PDF)))
    print('农商行补录 %d 笔（退款配对剔除 %d 组）' % (len(rcb_extra), n_pair))

ALI_MAP = {'生活日用': '生活日用', '餐饮': '餐饮', '交通': '交通出行', '生活服务': '生活服务',
           '购物': '购物', '医疗保健': '医疗健康', '穿搭美容': '服饰美容', '休闲玩乐': '休闲娱乐',
           '学习': '教育学习', '酒店旅行': '酒店旅行', '人情社交': '人情往来', '爱车': '交通出行',
           '投资理财': '投资理财', '退款': '退款', '转账': '转账', '生意': '经营收入', '其他': '其他',
           '日用百货': '生活日用', '家居家装': '生活日用', '公共服务': '社会保障', '酒店旅游': '酒店旅行',
           '餐饮美食': '餐饮', '文化休闲': '休闲娱乐', '商业服务': '其他', '美容美发': '服饰美容',
           '服饰装扮': '服饰美容'}

WX_RULES = [
    (r'分分捐|腾讯公益|公益|捐款|慈善', '公益捐赠'),
    (r'医院|卫生院|眼视光|药房|大药房|诊所|医疗|体检|口腔|牙科', '医疗健康'),
    (r'大学|学院|学费|培训|驾驶员培训|书店|旧书网|图书|教育|学校|考试|报名费|课程|知网', '教育学习'),
    (r'中铁|铁路|12306|哈啰|滴滴|地铁|公交|加油|中石化|中石油|停车|高速|航空|机票|打车|充电|单车', '交通出行'),
    (r'餐饮|饭店|餐厅|汉堡|披萨|咖啡|奶茶|外卖|美食|小吃|火锅|烤肉|面馆|饺子|馄饨|酱香饼|'
     r'肯德基|麦当劳|必胜客|瑞幸|星巴克|蜜雪|茶姬|古茗|茶百道|喜茶|沪上阿姨|书亦|霸王茶|食堂|'
     r'烘焙|蛋糕|面包|烧烤|麻辣烫|米线|米粉|老乡鸡|冷饮|阿胶|鸡排|便当|快餐|酒楼|茶楼', '餐饮'),
    (r'拼多多|淘宝|天猫|京东|得物|闲鱼|转转|唯品会|苏宁|商城|百货|优衣库|名创|快团团|团购|抖音电商', '购物'),
    (r'美团|饿了么|电影|影城|影院|游戏|腾讯天游|KTV|网吧|健身|旅游|门票|演出|'
     r'快手|抖音|哔哩哔哩|B站|爱奇艺|优酷|腾讯视频|网易|景区|漂流|水滑|乐园|公园|滑道', '休闲娱乐'),
    (r'造型|理发|美发|剪发|美甲|美容|护肤|服饰|鞋|衣', '服饰美容'),
    (r'山姆|超市|便利店|盒马|永辉|大润发|沃尔玛|罗森|全家|美宜佳|果业|水果|蔬菜|生鲜|'
     r'商店|副食|食品|日用|文具|五金', '生活日用'),
    (r'话费|流量|联通|移动|电信|宽带', '通讯'),
    (r'电费|水费|燃气|物业|房租|租金|住宿|酒店|民宿|公寓', '居住'),
    (r'旅行社|交运|售票|旅行|宾馆|客栈', '酒店旅行'),
    (r'红包|转账|亲属卡|妈妈|爸爸|姐|哥|弟|妹', '人情往来'),
    (r'零钱通|理财通|基金(?!会)|证券|保险|余额宝|理财', '投资理财'),
    (r'退款', '退款'),
]

def unify_wx(rec):
    text = ' '.join([str(rec['交易对方']), str(rec['说明']), str(rec['原始分类'])])
    if re.search(r'充值', str(rec['说明'])) and re.search(r'大学|学院', str(rec['交易对方'])):
        return '餐饮'
    if rec['方向'] == '不计收支':
        if re.search(r'零钱通|理财通|基金|保险', text):
            return '投资理财'
        if re.search(r'红包|转账', text):
            return '转账'
    for pat, cat in WX_RULES:
        if re.search(pat, text):
            return cat
    return '其他'

ALI_SPLIT = []

def unify_ali(rec):
    text = '%s %s' % (rec['交易对方'], rec['说明'])
    amt = rec['金额']
    for pat, cat, cond in ALI_SPLIT:
        if re.search(pat, text) and cond(amt):
            return cat
    return ALI_MAP.get(rec['原始分类'], '其他')

def is_campus_top_up(rec):
    return (
        rec['渠道'] == '微信'
        and rec['交易对方'] == os.environ.get('CAMPUS_PAYEE', '示例学校')
        and rec['说明'] == '微信充值'
        and rec['状态'] == '支付成功'
    )

for r in wx_raw:
    if is_campus_top_up(r):
        r['方向'] = '不计收支'
        r['统一分类'] = '充值转存'
    else:
        r['统一分类'] = unify_wx(r)
for r in ali_raw:
    r['统一分类'] = unify_ali(r)

BANK_CAT = {

}
for r in bank_extra:
    r['统一分类'] = BANK_CAT.get(r['交易对方'], unify_ali(r))
for r in rcb_extra:
    r['统一分类'] = unify_ali(r)

def campus_record(dt, amount, place, terminal, kind, account, tid, source):
    category = '其他'
    if re.search(r'食堂|餐厅', place):
        category = '餐饮'
    elif '校医院' in place:
        category = '医疗健康'
    return dict(dt=dt, 渠道='校园卡', 方向='支出', 金额=amount,
                统一分类=category, 原始分类=kind, 交易对方=place,
                说明=f'终端号 {terminal}' if terminal else '校园卡消费',
                账户=f'校园卡({account})', 状态='消费成功', 单号=tid, 文件=source)

def read_campus_records():

    with open(os.path.join(_HERE, '_一卡通流水.json'), encoding='utf-8') as f:
        legacy = json.load(f)
    records = {}
    for row in legacy:
        if row['操作类型'] != '消费流水':
            continue
        dt = datetime.datetime.fromisoformat(row['记账时间'][:16])
        tid = f"CARD-{dt:%Y%m%d-%H%M}-{row['序号']}"
        place = re.sub(r'^\d+-', '', row['消费区域']).strip()[:40]
        records[tid] = campus_record(dt, abs(float(row['出账'])), place, row.get('终端号'),
                                     '消费流水', '校园卡', tid, '一卡通流水')

    pattern = os.path.join(BASE, '校园卡', '校园卡流水_*.xlsx')
    fields = ('卡账号', '消费时间', '消费地点', '终端编号', '交易类型', '出账', '进账', '余额(元)')
    for path in sorted(glob.glob(pattern)):
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            sheet = workbook.active
            sheet.reset_dimensions()
            rows = iter(sheet.values)
            header = next(rows, ())
            if any(field not in header for field in fields):
                raise ValueError(f'校园卡流水缺少必需列：{path}')
            indexes = [header.index(field) for field in fields]
            for row in rows:
                account, timestamp, place, terminal, kind, debit, credit, balance = (
                    str(row[i] if row[i] is not None else '').strip() for i in indexes
                )
                if kind != '消费':
                    continue
                amount = float(debit)
                if amount <= 0 or float(credit or 0) != 0:
                    raise ValueError(f'校园卡消费金额异常：{path} {timestamp}')
                dt = datetime.datetime.fromisoformat(timestamp)
                fingerprint = '|'.join((account, timestamp, terminal, debit, balance))
                tid = 'CARD-' + hashlib.sha256(fingerprint.encode()).hexdigest()[:24]
                records.setdefault(tid, campus_record(dt, amount, place, terminal, kind,
                                                      account, tid, os.path.basename(path)))
        finally:
            workbook.close()
    return list(records.values())

campus_raw = read_campus_records()
all_rec = sorted(wx_raw + ali_raw + bank_extra + rcb_extra + campus_raw, key=lambda x: x['dt'])
channel_counts = Counter(r['渠道'] for r in all_rec)
channel_summary = '、'.join(f'{name} {count} 笔' for name, count in channel_counts.items())
print(f'合计 {len(all_rec)} 笔（{channel_summary}）')

wb2 = Workbook()
THIN = Side(style='thin', color='D9D9D9')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_FILL = PatternFill('solid', fgColor='1F4E79')
HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=14, color='1F4E79')
SUB_FILL = PatternFill('solid', fgColor='DDEBF7')
CENTER = Alignment(horizontal='center', vertical='center')

ws = wb2.active
ws.title = '说明'
ws.column_dimensions['A'].width = 16
ws.column_dimensions['B'].width = 96
ws['A1'] = '账单合并总表'
ws['A1'].font = TITLE_FONT
ws.merge_cells('A1:B1')
info = [
    ('生成时间', datetime.datetime.now().strftime('%Y-%m-%d %H:%M')),
    ('数据来源', '微信、支付宝及银行原始流水，校园卡历史导出和校园卡目录下的 Excel 流水'),
    ('账本区间', '%s → %s' % (all_rec[0]['dt'].strftime('%Y-%m-%d'), all_rec[-1]['dt'].strftime('%Y-%m-%d'))),
    ('明细笔数', f'{channel_summary}，共 {len(all_rec)} 笔'),
    ('', ''),

    ('', ''),
    ('【统计口径】', ''),
    ('收入 / 支出', '仅统计方向明确标记为“收入”“支出”的记录。'),
    ('不计收支', '微信的“转入零钱通”“理财通买入”“零钱提现”，支付宝的“余额宝自动转入”“蚂蚁财富买入”“退款”等，'
              '属账户间搬移或资金回流，单列不计入收支，避免虚增。'),
    ('统一分类', '支付宝沿用其自带记账分类（做了少量归并）；微信按交易对方与商品关键词映射到同一套分类。'
              '关键词规则见“分类汇总”页脚注，未命中归入“其他”。'),
    ('', ''),
    ('【覆盖不均提示】', ''),
    ('', '各渠道的覆盖时间以实际导入流水为准。'),
]
r = 3
for k, v in info:
    ws.cell(r, 1, k).font = Font(bold=True, color='C00000' if k.startswith('【') or (k and k[0].isdigit()) else '000000')
    c = ws.cell(r, 2, v)
    c.alignment = Alignment(wrap_text=True, vertical='top')
    ws.row_dimensions[r].height = 15 if len(v) < 60 else (30 if len(v) < 120 else 46)
    r += 1

ws = wb2.create_sheet('明细总表')
cols = ['日期', '时间', '月份', '年份', '渠道', '收支', '金额', '统一分类', '原始分类',
        '交易对方', '商品说明', '支付账户', '状态', '交易单号', '来源文件']
widths = [11, 9, 9, 7, 8, 9, 11, 12, 18, 30, 40, 26, 11, 30, 34]
for i, (c, w) in enumerate(zip(cols, widths), start=1):
    cell = ws.cell(1, i, c)
    cell.fill = HDR_FILL; cell.font = HDR_FONT; cell.alignment = CENTER; cell.border = BORDER
    ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = 'A2'

for i, rec in enumerate(all_rec, start=2):
    vals = [rec['dt'].date(), rec['dt'].time(), rec['dt'].strftime('%Y-%m'),
            int(rec['dt'].strftime('%Y')), rec['渠道'], rec['方向'], round(rec['金额'], 2),
            rec['统一分类'], rec['原始分类'], rec['交易对方'], rec['说明'], rec['账户'],
            rec['状态'], rec['单号'], rec['文件']]
    for j, v in enumerate(vals, start=1):
        cell = ws.cell(i, j, v)
        cell.border = BORDER
        cell.font = Font(size=9)
        if j == 7:
            cell.number_format = '#,##0.00'
        if j in (1, 2, 3, 4, 5, 6):
            cell.alignment = CENTER
    if rec['方向'] == '支出':
        ws.cell(i, 7).font = Font(size=9, color='C00000')
    elif rec['方向'] == '收入':
        ws.cell(i, 7).font = Font(size=9, color='2E7D32')
ws.auto_filter.ref = 'A1:O%d' % (len(all_rec) + 1)

ws = wb2.create_sheet('月度汇总')
head = ['月份', '微信-收入', '微信-支出', '支付宝-收入', '支付宝-支出', '合计收入', '合计支出', '净额']
widths = [10, 13, 13, 13, 13, 13, 13, 13]
for i, (c, w) in enumerate(zip(head, widths), start=1):
    cell = ws.cell(1, i, c)
    cell.fill = HDR_FILL; cell.font = HDR_FONT; cell.alignment = CENTER; cell.border = BORDER
    ws.column_dimensions[get_column_letter(i)].width = w

months = sorted({r['dt'].strftime('%Y-%m') for r in all_rec})
mstat = defaultdict(lambda: {'微信': [0.0, 0.0], '支付宝': [0.0, 0.0], '中行卡': [0.0, 0.0], '农商行卡': [0.0,0.0], '校园卡': [0.0,0.0]})
for rec in all_rec:
    if rec['方向'] == '不计收支':
        continue
    m = rec['dt'].strftime('%Y-%m')
    idx = 0 if rec['方向'] == '收入' else 1
    mstat[m][rec['渠道']][idx] += rec['金额']

row = 2
for m in months:
    s = mstat[m]
    wi, we = s['微信']; ai, ae = s['支付宝']; bi, be = (sum(v[i] for k,v in s.items() if k not in ('微信','支付宝')) for i in (0,1))
    vals = [m, round(wi, 2), round(we, 2), round(ai, 2), round(ae, 2),
            round(wi + ai + bi, 2), round(we + ae + be, 2),
            round(wi + ai + bi - we - ae - be, 2)]
    for j, v in enumerate(vals, start=1):
        cell = ws.cell(row, j, v)
        cell.border = BORDER
        if j > 1:
            cell.number_format = '#,##0.00'
            if j == 8:
                cell.font = Font(bold=True, color='C00000' if v < 0 else '2E7D32')
        else:
            cell.alignment = CENTER
    row += 1

tot = [ '合计', round(sum(mstat[m]['微信'][0] for m in months), 2), round(sum(mstat[m]['微信'][1] for m in months), 2),
        round(sum(mstat[m]['支付宝'][0] for m in months), 2), round(sum(mstat[m]['支付宝'][1] for m in months), 2)]
income, expense = [sum(v[i] for m in months for v in mstat[m].values()) for i in (0,1)]
tot += [round(income,2), round(expense,2), round(income-expense,2)]
for j, v in enumerate(tot, start=1):
    cell = ws.cell(row, j, v)
    cell.fill = SUB_FILL; cell.font = Font(bold=True); cell.border = BORDER
    if j > 1:
        cell.number_format = '#,##0.00'
ws.freeze_panes = 'B2'

ws = wb2.create_sheet('分类汇总')
head = ['统一分类', '微信-笔数', '微信-金额', '支付宝-笔数', '支付宝-金额', '合计笔数', '合计金额', '占支出比']
widths = [13, 11, 13, 12, 13, 11, 13, 10]
for i, (c, w) in enumerate(zip(head, widths), start=1):
    cell = ws.cell(1, i, c)
    cell.fill = HDR_FILL; cell.font = HDR_FONT; cell.alignment = CENTER; cell.border = BORDER
    ws.column_dimensions[get_column_letter(i)].width = w

cstat = defaultdict(lambda: {'微信': [0, 0.0], '支付宝': [0, 0.0], '中行卡': [0, 0.0], '农商行卡': [0,0.0], '校园卡': [0,0.0]})
for rec in all_rec:
    if rec['方向'] != '支出':
        continue
    s = cstat[rec['统一分类']]
    s[rec['渠道']][0] += 1
    s[rec['渠道']][1] += rec['金额']
grand = sum(sum(pair[1] for pair in v.values()) for v in cstat.values())
row = 2
for cat, s in sorted(cstat.items(), key=lambda x: -(sum(pair[1] for pair in x[1].values()))):
    wc, wa = s['微信']; ac, aa = s['支付宝']; bc, ba = (sum(v[i] for k,v in s.items() if k not in ('微信','支付宝')) for i in (0,1))
    vals = [cat, wc, round(wa, 2), ac, round(aa, 2), wc + ac + bc,
            round(wa + aa + ba, 2), round((wa + aa + ba) / grand, 4) if grand else 0]
    for j, v in enumerate(vals, start=1):
        cell = ws.cell(row, j, v)
        cell.border = BORDER
        if j in (3, 5, 7):
            cell.number_format = '#,##0.00'
        if j == 8:
            cell.number_format = '0.0%'
        if j in (2, 4, 6):
            cell.alignment = CENTER
    row += 1
for j, v in enumerate(['合计', sum(s['微信'][0] for s in cstat.values()), round(sum(s['微信'][1] for s in cstat.values()), 2),
                       sum(s['支付宝'][0] for s in cstat.values()), round(sum(s['支付宝'][1] for s in cstat.values()), 2),
                       sum(sum(pair[0] for pair in s.values()) for s in cstat.values()), round(grand, 2), 1.0], start=1):
    cell = ws.cell(row, j, v)
    cell.fill = SUB_FILL; cell.font = Font(bold=True); cell.border = BORDER
    if j in (3, 5, 7):
        cell.number_format = '#,##0.00'
    if j == 8:
        cell.number_format = '0.0%'
row += 2
ws.cell(row, 1, '注：本页仅统计“支出”，不含收入与不计收支。微信分类由关键词映射，规则如下：').font = Font(italic=True, size=9)
row += 1
for pat, cat in WX_RULES:
    ws.cell(row, 1, cat).font = Font(size=9, bold=True)
    ws.cell(row, 2, pat)
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=8)
    row += 1
row += 1
ws.cell(row, 1, '支付宝分类取自回单中的交易分类。')

ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
ws.row_dimensions[row].height = 30
ws.freeze_panes = 'B2'

ws = wb2.create_sheet('支出TOP商户')
head = ['排名', '交易对方', '渠道', '笔数', '合计金额', '单笔均值', '最大单笔']
widths = [6, 40, 9, 8, 13, 11, 11]
for i, (c, w) in enumerate(zip(head, widths), start=1):
    cell = ws.cell(1, i, c)
    cell.fill = HDR_FILL; cell.font = HDR_FONT; cell.alignment = CENTER; cell.border = BORDER
    ws.column_dimensions[get_column_letter(i)].width = w

agg = defaultdict(lambda: [0, 0.0, 0.0, ''])
for rec in all_rec:
    if rec['方向'] != '支出':
        continue
    k = (rec['渠道'], rec['交易对方'] or '(空)')
    a = agg[k]
    a[0] += 1; a[1] += rec['金额']; a[2] = max(a[2], rec['金额'])
top = sorted(agg.items(), key=lambda x: -x[1][1])[:50]
row = 2
for n, ((ch, party), (cnt, amt, mx, _z)) in enumerate(top, start=1):
    for j, v in enumerate([n, party, ch, cnt, round(amt, 2), round(amt / cnt, 2), round(mx, 2)], start=1):
        cell = ws.cell(row, j, v)
        cell.border = BORDER; cell.font = Font(size=9)
        if j in (5, 6, 7):
            cell.number_format = '#,##0.00'
        if j in (1, 3, 4):
            cell.alignment = CENTER
    row += 1
ws.freeze_panes = 'A2'

ws = wb2.create_sheet('核对报告')
ws.column_dimensions['A'].width = 34
for c in 'BCDEF':
    ws.column_dimensions[c].width = 14
ws['A1'] = '数据源核对'
ws['A1'].font = TITLE_FONT

rows_ck = [
    ('', ''),
    ('一、各源规模', ''),
    ('数据源', '笔数', '收入', '支出', '时间区间'),
    ('微信官方 xlsx（去重后）', len(wx_raw), round(sum(r['金额'] for r in wx_raw if r['方向'] == '收入'), 2),
     round(sum(r['金额'] for r in wx_raw if r['方向'] == '支出'), 2),
     '%s ~ %s' % (min(r['dt'] for r in wx_raw).strftime('%Y-%m-%d'), max(r['dt'] for r in wx_raw).strftime('%Y-%m-%d'))),
    ('支付宝（记账同步 + 官方回单）', len(ali_raw), round(sum(r['金额'] for r in ali_raw if r['方向'] == '收入'), 2),
     round(sum(r['金额'] for r in ali_raw if r['方向'] == '支出'), 2),
     '%s ~ %s' % (min(r['dt'] for r in ali_raw).strftime('%Y-%m-%d'), max(r['dt'] for r in ali_raw).strftime('%Y-%m-%d'))),
    ('记账App xls（未并入）', len(book_raw), round(sum(r['金额'] for r in book_raw if r['方向'] == '收入'), 2),
     round(sum(r['金额'] for r in book_raw if r['方向'] == '支出'), 2),
     '%s ~ %s' % (min(r['dt'] for r in book_raw).strftime('%Y-%m-%d'), max(r['dt'] for r in book_raw).strftime('%Y-%m-%d'))),
    ('', ''),
    ('二、交叉核对结果', ''),
    ('比对项', '结果', '', '', '说明'),

    ('微信跨文件重复单号', '%d 笔' % len(dup_tid), '', '', '已去重'),
    ('', ''),
    ('三、金额勾稽', ''),
    ('微信 收入 - 支出', round(sum(r['金额'] for r in wx_raw if r['方向'] == '收入') - sum(r['金额'] for r in wx_raw if r['方向'] == '支出'), 2), '', '', '不含“不计收支”'),
    ('支付宝 收入 - 支出', round(sum(r['金额'] for r in ali_raw if r['方向'] == '收入') - sum(r['金额'] for r in ali_raw if r['方向'] == '支出'), 2), '', '', '不含“不计收支”'),
    ('微信 不计收支合计', round(sum(r['金额'] for r in wx_raw if r['方向'] == '不计收支'), 2), '', '', '转账/零钱通/理财通等账户搬移，非真实收支'),
    ('支付宝 不计收支合计', round(sum(r['金额'] for r in ali_raw if r['方向'] == '不计收支'), 2), '', '', '蚂蚁财富买入/余额宝转入/退款回流'),
    ('', ''),
    ('四、未归类提示', ''),
    ('微信归入“其他”的支出', '%d 笔 / %.2f 元' % (sum(1 for r in wx_raw if r['统一分类'] == '其他' and r['方向'] == '支出'),
                                    sum(r['金额'] for r in wx_raw if r['统一分类'] == '其他' and r['方向'] == '支出')),
     '', '', '如需更细分类，可在“分类汇总”页脚注的规则表里补充关键词'),
]
row = 2
for item in rows_ck:
    for j, v in enumerate(item, start=1):
        cell = ws.cell(row, j, v)
        cell.border = BORDER
        cell.alignment = Alignment(vertical='center', wrap_text=(j == 5))
        if j == 1 and (str(v).startswith(('一、', '二、', '三、', '四、'))):
            cell.font = Font(bold=True, size=11, color='1F4E79')
            cell.fill = SUB_FILL
        elif j == 1:
            cell.font = Font(size=9, bold=str(v) in ('数据源', '比对项'))
    ws.row_dimensions[row].height = 15
    row += 1

wb2.save(OUT)
print('已生成:', OUT)
print('明细行数:', len(all_rec), '| 微信', len(wx_raw), '| 支付宝', len(ali_raw), '| 重复单号', len(dup_tid))
