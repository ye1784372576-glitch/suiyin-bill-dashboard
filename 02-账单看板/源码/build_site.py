# -*- coding: utf-8 -*-
"""把数据与各功能模块内联进 template.html，产出单文件看板"""
import io, os

BASE = os.path.dirname(os.path.abspath(__file__))   # 源码目录
OUTD = os.path.dirname(BASE)                        # 02-账单看板

def rd(f):
    return io.open(os.path.join(BASE, f), encoding="utf-8").read()

html = rd("template.html")
import sys
if '--private' in sys.argv:
    OUTD = os.path.join(OUTD, 'private')
    with io.open(os.path.join(OUTD, 'data.js'), encoding='utf-8') as fh:
        data = fh.read().strip()
    html = html.replace('href="使用说明.html"', 'href="../使用说明.html"')
else:
    data = rd("data.js").strip()

MODS = [
    ("/*__PANEL_CSS__*/",   rd("panel.css"),  "panel.css"),
    ("/*__FEAT_CSS__*/",    rd("feat.css"),   "feat.css"),
    ("/*__FEAT2_CSS__*/",   rd("feat2.css"),  "feat2.css"),
    ("/*__LEARN_CSS__*/",   rd("learn.css"),  "learn.css"),
    ("/*__INVEST_CSS__*/",  rd("invest.css"), "invest.css"),
    ("<!--__PANEL_HTML__-->", rd("panel.html"), "panel.html"),
    ("<!--__FEAT_SECTIONS__-->", rd("feat.html"), "feat.html"),
    ("<!--__FEAT2_SECTIONS__-->", rd("feat2.html"), "feat2.html"),
    ("<!--__INVEST_SECTIONS__-->", rd("invest.html"), "invest.html"),
    ("//__LEARN_JS__",      rd("learn.js"),   "learn.js"),
    ("//__PANEL_JS__",      rd("panel.js"),   "panel.js"),
    ("//__FEAT_JS__",       rd("feat.js"),    "feat.js"),
    ("//__FEAT2_JS__",      rd("feat2.js"),   "feat2.js"),
    ("//__INVEST_JS__",     rd("invest.js"),  "invest.js"),
]

assert "__DATA__" in html, "缺少数据占位"
html = html.replace("__DATA__", data)

for mark, content, name in MODS:
    assert mark in html, "缺少占位: " + name
    html = html.replace(mark, content)

assert ("__DATA__" not in html and "__PANEL_" not in html and "__FEAT_" not in html
        and "__LEARN_" not in html and "__FEAT2_" not in html
        and "__INVEST_" not in html), "仍有未替换的占位"

out = os.path.join(OUTD, "账单看板.html")
io.open(out, "w", encoding="utf-8").write(html)
print("生成: %s (%.0f KB)" % (out, os.path.getsize(out) / 1024))
for _, c, n in MODS:
    print("  %-12s %.1f KB" % (n, len(c.encode()) / 1024))
print("  数据         %.1f KB" % (len(data.encode()) / 1024))
