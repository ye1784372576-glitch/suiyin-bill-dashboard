
"""把合并总表导出为网站用的 JSON"""
import sys, os, json, datetime
_HERE = os.path.dirname(os.path.abspath(__file__))
_TOP  = os.path.dirname(os.path.dirname(_HERE))
sys.path.insert(0, os.path.join(_HERE, 'pylib'))
from openpyxl import load_workbook
from collections import defaultdict

BASE = os.path.dirname(_HERE)
XLSX = os.path.join(BASE, "账单合并总表_2023-2026.xlsx")

wb = load_workbook(XLSX)
ws = wb["明细总表"]

rows = []
skipped_closed = 0
for r in ws.iter_rows(min_row=2, values_only=True):
    if r[0] is None:
        continue

    if str(r[12] or '').strip() == '交易关闭':
        skipped_closed += 1
        continue
    d = r[0]
    if isinstance(d, datetime.datetime):
        ds = d.strftime("%Y-%m-%d")
    else:
        ds = d.strftime("%Y-%m-%d")
    t = r[1]
    ts = t.strftime("%H:%M") if isinstance(t, datetime.time) else ""
    rows.append([
        ds, ts, r[2] or ds[:7], int(r[3] or ds[:4]), r[4] or "", r[5] or "",
        round(float(r[6] or 0), 2), r[7] or "其他", r[8] or "",
        (r[9] or "")[:60], (r[10] or "")[:80], r[11] or "", r[12] or ""
    ])

rows.sort(key=lambda x: (x[0], x[1]))

def agg(keyf):
    z = defaultdict(lambda: {"i": 0.0, "e": 0.0, "n": 0.0, "ic": 0, "ec": 0, "nc": 0})
    for x in rows:
        k = keyf(x)
        o = z[k]
        if x[5] == "收入":
            o["i"] += x[6]; o["ic"] += 1
        elif x[5] == "支出":
            o["e"] += x[6]; o["ec"] += 1
        else:
            o["n"] += x[6]; o["nc"] += 1
    return {k: {kk: (round(vv, 2) if isinstance(vv, float) else vv) for kk, vv in v.items()}
            for k, v in sorted(z.items())}

monthly = agg(lambda x: x[2])
yearly = agg(lambda x: str(x[3]))
by_cat = agg(lambda x: x[7])
by_ch = agg(lambda x: x[4])

party = defaultdict(lambda: {"amt": 0.0, "n": 0, "cat": ""})
for x in rows:
    if x[5] == "支出":
        p = x[9] or "(未知)"
        party[p]["amt"] += x[6]
        party[p]["n"] += 1
        party[p]["cat"] = x[7]
top_party = sorted(party.items(), key=lambda kv: -kv[1]["amt"])[:40]
top_party = [[k, round(v["amt"], 2), v["n"], v["cat"]] for k, v in top_party]

pivot = defaultdict(lambda: defaultdict(float))
for x in rows:
    if x[5] == "支出":
        pivot[x[7]][x[2]] += x[6]
pivot = {k: {m: round(v, 2) for m, v in mm.items()} for k, mm in pivot.items()}

daily = defaultdict(float)
for x in rows:
    if x[5] == "支出":
        daily[x[0]] += x[6]
daily = {k: round(v, 2) for k, v in sorted(daily.items())}

END = max(x[0] for x in rows)
SCHOOL = os.environ.get("SCHOOL_START", END[:4]+"-01-01")
EXCL = {"社会保障", "医疗健康", "人情往来"}
srows = [x for x in rows if x[0] >= SCHOOL and x[5] == "支出"]
life = [x for x in srows if x[7] not in EXCL]
once = [x for x in srows if x[7] in EXCL]

span_days = (datetime.date.fromisoformat(END) - datetime.date.fromisoformat(SCHOOL)).days + 1

school = {
    "start": SCHOOL,
    "end": END,
    "days": span_days,
    "total": round(sum(x[6] for x in srows), 2),
    "count": len(srows),
    "life": round(sum(x[6] for x in life), 2),
    "once": round(sum(x[6] for x in once), 2),
    "onceItems": [[x[0], x[7], x[6], x[9]] for x in sorted(once, key=lambda y: -y[6])[:15]],
}
lc = defaultdict(float)
for x in life:
    lc[x[7]] += x[6]
school["lifeCat"] = {k: round(v, 2) for k, v in sorted(lc.items(), key=lambda kv: -kv[1])}

data = {
    "rows": rows,
    "monthly": monthly,
    "yearly": yearly,
    "byCat": by_cat,
    "byCh": by_ch,
    "topParty": top_party,
    "pivot": pivot,
    "daily": daily,
    "school": school,
    "meta": {
        "exported": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
        "count": len(rows),
        "first": rows[0][0] if rows else "",
        "last": rows[-1][0] if rows else "",
        "income": round(sum(x[6] for x in rows if x[5] == "收入"), 2),
        "expense": round(sum(x[6] for x in rows if x[5] == "支出"), 2),
        "neutral": round(sum(x[6] for x in rows if x[5] == "不计收支"), 2),
        "cats": sorted({x[7] for x in rows}),
    },
}

private = os.path.join(BASE, "private")
os.makedirs(private, exist_ok=True)
out = os.path.join(private, "data.js")
os.makedirs(os.path.dirname(out), exist_ok=True)
with open(out, "w", encoding="utf-8") as f:
    f.write("window.DATA = ")
    json.dump(data, f, ensure_ascii=False, separators=(",", ":"))
    f.write(";\n")

size = os.path.getsize(out) / 1024
print("导出完成: %s (%.0f KB)" % (out, size))
print("明细 %d 笔 | %s ~ %s" % (len(rows), data["meta"]["first"], data["meta"]["last"]))
print("已剔除交易关闭 %d 笔（订单未成立、钱未实际进出）" % skipped_closed)
print("收入 %.2f 支出 %.2f 不计收支 %.2f" % (data["meta"]["income"], data["meta"]["expense"], data["meta"]["neutral"]))
print("月份数 %d | 分类数 %d" % (len(monthly), len(by_cat)))
print("开学后 %d 天: 总计 %.2f 常规 %.2f 一次性 %.2f" % (span_days, school["total"], school["life"], school["once"]))
