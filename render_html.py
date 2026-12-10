# -*- coding: utf-8 -*-
"""
render_html.py —— 把用例表和缺陷单渲染成 HTML，供浏览器截图用
（Excel 直接截图容易被弹窗遮挡，渲染成网页再截更干净、也更适合放进作品集）
"""

import html
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from gen_docs import BUGS, BUG_HEADERS, CASES, CASE_HEADERS  # noqa: E402

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(BASE_DIR, "screenshots")
os.makedirs(OUT_DIR, exist_ok=True)

CSS = """
* { box-sizing: border-box; }
body { margin: 0; padding: 32px 36px; background: #eef2f7;
       font-family: "Microsoft YaHei", "Segoe UI", sans-serif; color: #1f2d3d; }
.card { background: #fff; border-radius: 10px; padding: 26px 28px 30px;
        box-shadow: 0 6px 24px rgba(31,78,121,.13); }
h1 { margin: 0 0 6px; font-size: 25px; color: #1f4e79; letter-spacing: .5px; }
.sub { color: #6b7a8d; font-size: 13px; margin-bottom: 20px; }
.kpis { display: flex; gap: 14px; margin-bottom: 22px; }
.kpi { flex: 1; background: #f5f9fd; border-left: 4px solid #1f4e79;
       border-radius: 6px; padding: 12px 16px; }
.kpi .v { font-size: 25px; font-weight: 700; color: #1f4e79; line-height: 1.15; }
.kpi .l { font-size: 12px; color: #6b7a8d; margin-top: 3px; }
.kpi.red { border-left-color: #c00000; } .kpi.red .v { color: #c00000; }
.kpi.orange { border-left-color: #e8752a; } .kpi.orange .v { color: #e8752a; }
table { width: 100%; border-collapse: collapse; font-size: 11.5px; }
th { background: #1f4e79; color: #fff; font-weight: 600; padding: 9px 8px;
     text-align: left; border: 1px solid #16405f; font-size: 11.5px; }
td { padding: 7px 8px; border: 1px solid #d9e2ec; vertical-align: top; line-height: 1.5; }
tr:nth-child(even) td { background: #fafcfe; }
.pass { color: #2e7d32; font-weight: 700; text-align: center; }
.fail { color: #c00000; font-weight: 700; text-align: center; }
.tag { display: inline-block; padding: 1px 7px; border-radius: 10px;
       font-size: 10.5px; font-weight: 700; }
.t-致命 { background: #f8cbad; color: #8b2500; }
.t-严重 { background: #ffd966; color: #7a5200; }
.t-一般 { background: #ddebf7; color: #1f4e79; }
td.mono { font-family: Consolas, monospace; font-size: 11px; color: #33475b; }
"""


def build_case_html():
    total = len(CASES)
    passed = sum(1 for c in CASES if c[10] == "通过")
    failed = total - passed
    rows = []
    for c in CASES:
        cls = "pass" if c[10] == "通过" else "fail"
        tds = []
        for i, v in enumerate(c):
            text = html.escape(str(v)).replace("\n", "<br>")
            if i == 10:
                tds.append(f'<td class="{cls}">{text}</td>')
            elif i == 4:
                tds.append(f'<td class="mono">{text}</td>')
            elif i in (0, 3, 9, 11):
                tds.append(f'<td style="text-align:center">{text}</td>')
            else:
                tds.append(f"<td>{text}</td>")
        rows.append("<tr>" + "".join(tds) + "</tr>")

    return f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8"><style>{CSS}</style></head><body>
<div class="card">
  <h1>用户管理服务 · 接口测试用例表</h1>
  <div class="sub">28 条用例覆盖 7 个接口 ｜ 测试工具：Postman ｜ 执行日期：2026-12-09</div>
  <div class="kpis">
    <div class="kpi"><div class="v">{total}</div><div class="l">用例总数</div></div>
    <div class="kpi"><div class="v">{passed}</div><div class="l">通过</div></div>
    <div class="kpi red"><div class="v">{failed}</div><div class="l">失败（发现缺陷）</div></div>
    <div class="kpi orange"><div class="v">{passed / total * 100:.1f}%</div><div class="l">用例通过率</div></div>
  </div>
  <table><thead><tr>{''.join(f'<th>{h}</th>' for h in CASE_HEADERS)}</tr></thead>
  <tbody>{''.join(rows)}</tbody></table>
</div></body></html>"""


def build_bug_html():
    rows = []
    for b in BUGS:
        tds = []
        for i, v in enumerate(b):
            text = html.escape(str(v)).replace("\n", "<br>")
            if i == 4:
                tds.append(f'<td style="text-align:center"><span class="tag t-{v}">{v}</span></td>')
            elif i in (0, 2, 3, 5, 10):
                tds.append(f'<td style="text-align:center">{text}</td>')
            else:
                tds.append(f"<td>{text}</td>")
        rows.append("<tr>" + "".join(tds) + "</tr>")

    fatal = sum(1 for b in BUGS if b[4] == "致命")
    major = sum(1 for b in BUGS if b[4] == "严重")
    minor = sum(1 for b in BUGS if b[4] == "一般")

    return f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8"><style>{CSS}
th {{ white-space: nowrap; }}
</style></head><body>
<div class="card">
  <h1>用户管理服务 · 缺陷单</h1>
  <div class="sub">10 条缺陷均可在本地稳定复现 ｜ 覆盖状态码语义、入参校验、异常处理三类问题</div>
  <div class="kpis">
    <div class="kpi"><div class="v">{len(BUGS)}</div><div class="l">缺陷总数</div></div>
    <div class="kpi red"><div class="v">{fatal}</div><div class="l">致命</div></div>
    <div class="kpi orange"><div class="v">{major}</div><div class="l">严重</div></div>
    <div class="kpi"><div class="v">{minor}</div><div class="l">一般</div></div>
  </div>
  <table><thead><tr>{''.join(f'<th>{h}</th>' for h in BUG_HEADERS)}</tr></thead>
  <tbody>{''.join(rows)}</tbody></table>
</div></body></html>"""


if __name__ == "__main__":
    p1 = os.path.join(OUT_DIR, "用例表.html")
    p2 = os.path.join(OUT_DIR, "缺陷单.html")
    with open(p1, "w", encoding="utf-8") as f:
        f.write(build_case_html())
    with open(p2, "w", encoding="utf-8") as f:
        f.write(build_bug_html())
    print("HTML 已生成：")
    print(" ", p1)
    print(" ", p2)
