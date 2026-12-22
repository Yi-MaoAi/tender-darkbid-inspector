#!/usr/bin/env python3
"""render_html.py — 把清标检查结论（check.json）渲染为单文件 HTML 报告（风格B：仪表盘）。

用法:
    python scripts/render_html.py check.json -o "清标检查报告.html"
    python scripts/render_html.py check.json          # 默认同目录同名 .html

要点:
- 纯标准库、单文件输出、不引用任何外部资源，离线可看、可打印。
- 只做展示：所有判定、证据、改法来自 check.json，不新增或改写结论。
- 未知 status 一律按 manual（待人工核）降级展示，绝不显示为通过。
"""
from __future__ import annotations

import argparse
import html
import json
import sys
from pathlib import Path

STATUS_LABEL = {"pass": "通过", "fail": "不通过", "manual": "待人工核", "na": "不适用"}
LAYER_NAME = {"A": "A 格式版式", "B": "B 正文身份", "C": "C 元数据", "D": "D 结构齐套"}
LAYER_ORDER = ["A", "B", "C", "D"]

CSS = r"""
:root{--bg:#f3f5f9;--panel:#fff;--ink:#17202b;--muted:#6b7787;--line:#e2e8f0;--brand:#4f46e5;--brand-soft:#eef2ff;
--pass:#059669;--pass-bg:#ecfdf5;--fail:#e11d48;--fail-bg:#fff1f2;--manual:#d97706;--manual-bg:#fffbeb;--na:#64748b;--na-bg:#f1f5f9}
@media(prefers-color-scheme:dark){:root{--bg:#0d1117;--panel:#151b24;--ink:#e6edf3;--muted:#8b98a9;--line:#26303d;--brand:#818cf8;--brand-soft:#1e1b4b;
--pass:#34d399;--pass-bg:#0b2a20;--fail:#fb7185;--fail-bg:#341017;--manual:#fbbf24;--manual-bg:#2f2208;--na:#94a3b8;--na-bg:#1e2530}}
*{box-sizing:border-box}
html{scroll-behavior:smooth}
body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.7 "Microsoft YaHei","PingFang SC","Noto Sans SC",system-ui,-apple-system,sans-serif}
.shell{display:grid;grid-template-columns:232px 1fr;min-height:100vh}
aside{position:sticky;top:0;height:100vh;padding:22px 16px;border-right:1px solid var(--line);background:var(--panel);overflow:auto}
.brand{font-weight:800;letter-spacing:.4px;font-size:15px;display:flex;align-items:center;gap:8px;margin-bottom:4px}
.brand i{width:10px;height:10px;border-radius:3px;background:var(--brand);display:inline-block}
aside .ver{font-size:11.5px;color:var(--muted);margin-bottom:18px}
nav a{display:flex;justify-content:space-between;gap:8px;text-decoration:none;color:var(--ink);padding:8px 10px;border-radius:8px;font-size:13px;margin-bottom:2px}
nav a:hover{background:var(--brand-soft);color:var(--brand)}
nav a .cnt{font-size:11px;color:var(--muted);background:var(--bg);padding:0 6px;border-radius:10px;line-height:18px}
aside .hint{margin-top:22px;font-size:11.5px;color:var(--muted);border-top:1px solid var(--line);padding-top:12px;line-height:1.8}
main{padding:26px 30px 50px;max-width:1280px;width:100%}
.top{display:flex;justify-content:space-between;align-items:flex-start;gap:16px;flex-wrap:wrap;margin-bottom:20px}
.top h1{margin:0 0 4px;font-size:22px}
.top .sub{color:var(--muted);font-size:13px}
.chip{font-size:12px;border:1px solid var(--line);background:var(--panel);border-radius:999px;padding:4px 12px;color:var(--muted);white-space:nowrap}
.kpis{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:14px;margin-bottom:16px}
.kpi{background:var(--panel);border:1px solid var(--line);border-radius:14px;padding:14px 16px}
.kpi .lbl{font-size:12px;color:var(--muted);display:flex;align-items:center;gap:6px}
.kpi .dot{width:8px;height:8px;border-radius:50%}
.kpi .val{font-size:30px;font-weight:800;line-height:1.25;margin-top:4px}
.kpi.fail .dot{background:var(--fail)} .kpi.fail .val{color:var(--fail)}
.kpi.manual .dot{background:var(--manual)} .kpi.manual .val{color:var(--manual)}
.kpi.pass .dot{background:var(--pass)} .kpi.pass .val{color:var(--pass)}
.kpi.na .dot{background:var(--na)} .kpi.na .val{color:var(--na)}
.kpi small{color:var(--muted);font-size:11.5px}
.dash{display:grid;grid-template-columns:1.25fr 1fr;gap:14px;margin-bottom:8px}
.panel{background:var(--panel);border:1px solid var(--line);border-radius:14px;padding:16px 18px}
.panel h3{margin:0 0 12px;font-size:13.5px;color:var(--muted);font-weight:700;letter-spacing:.3px}
.stack{display:flex;height:12px;border-radius:99px;overflow:hidden;background:var(--bg)}
.stack span{display:block;height:100%}
.stack .pass{background:var(--pass)}.stack .fail{background:var(--fail)}.stack .manual{background:var(--manual)}.stack .na{background:var(--na)}
.legend{display:flex;gap:14px;flex-wrap:wrap;margin-top:10px;font-size:12px;color:var(--muted)}
.legend i{display:inline-block;width:8px;height:8px;border-radius:2px;margin-right:5px}
.bars{display:grid;gap:9px}
.bar-row{display:grid;grid-template-columns:104px 1fr 34px;align-items:center;gap:8px;font-size:12.5px}
.bar-track{height:8px;background:var(--bg);border-radius:99px;overflow:hidden;display:flex}
.bar-track i{display:block;height:100%}
.bar-track i.pass{background:var(--pass)}.bar-track i.fail{background:var(--fail)}.bar-track i.manual{background:var(--manual)}.bar-track i.na{background:var(--na)}
section{margin-top:26px;scroll-margin-top:14px}
.sec-head{display:flex;align-items:baseline;gap:10px;margin:0 0 12px;flex-wrap:wrap}
.sec-head h2{margin:0;font-size:16.5px}
.sec-head .desc{font-size:12.5px;color:var(--muted)}
.cards{display:grid;gap:10px}
details.card{background:var(--panel);border:1px solid var(--line);border-left:4px solid var(--line);border-radius:12px;padding:0}
details.card.fail{border-left-color:var(--fail)}
details.card.manual{border-left-color:var(--manual)}
details.card.pass{border-left-color:var(--pass)}
details.card.na{border-left-color:var(--na)}
details.card summary{list-style:none;cursor:pointer;padding:12px 16px;display:flex;align-items:center;gap:10px;flex-wrap:wrap}
details.card summary::-webkit-details-marker{display:none}
details.card summary::after{content:"展开";margin-left:auto;font-size:12px;color:var(--muted)}
details.card[open] summary::after{content:"收起"}
.idchip{font-family:ui-monospace,Consolas,monospace;font-weight:700;font-size:12.5px;padding:1px 8px;border-radius:6px;background:var(--brand-soft);color:var(--brand)}
.card.fail .idchip{background:var(--fail-bg);color:var(--fail)}
.card.manual .idchip{background:var(--manual-bg);color:var(--manual)}
.card.pass .idchip{background:var(--pass-bg);color:var(--pass)}
.card.na .idchip{background:var(--na-bg);color:var(--na)}
.card .title{font-weight:700;font-size:13.5px;flex:1;min-width:200px}
.pill{font-size:11.5px;font-weight:700;padding:1px 8px;border-radius:999px;white-space:nowrap}
.pill.pass{color:var(--pass);background:var(--pass-bg)}.pill.fail{color:var(--fail);background:var(--fail-bg)}
.pill.manual{color:var(--manual);background:var(--manual-bg)}.pill.na{color:var(--na);background:var(--na-bg)}
.card .body{padding:12px 16px 14px;display:grid;gap:8px;border-top:1px dashed var(--line)}
.kv{display:grid;grid-template-columns:78px 1fr;gap:8px;font-size:13px}
.kv .k{color:var(--muted);font-size:12px;padding-top:1px}
.src{font-size:12px;color:var(--muted)}
.quote{color:var(--ink);background:var(--bg);border-radius:8px;padding:8px 10px;font-size:12.5px;white-space:pre-wrap}
.fixbox{background:var(--manual-bg);border-radius:8px;padding:8px 10px;font-size:12.5px;display:block}
.fail .fixbox{background:var(--fail-bg)}
.fixbox b{font-size:11.5px;display:block;color:var(--muted);margin-bottom:2px;font-weight:700}
.alertbar{background:var(--fail-bg);color:var(--fail);border-radius:12px;padding:11px 16px;font-size:13px;margin-bottom:6px}
.notes{display:grid;gap:8px}
.notes .n{background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:10px 14px;font-size:13px}
footer{margin-top:30px;color:var(--muted);font-size:12px;display:flex;justify-content:space-between;gap:12px;flex-wrap:wrap}
@media(max-width:900px){.shell{grid-template-columns:1fr}aside{position:static;height:auto;border-right:0;border-bottom:1px solid var(--line)}nav{display:flex;flex-wrap:wrap;gap:4px}.dash{grid-template-columns:1fr}.kpis{grid-template-columns:repeat(2,1fr)}main{padding:18px 16px 40px}}
@media print{aside{display:none}.shell{display:block}main{padding:0}details.card{break-inside:avoid}details.card summary::after{display:none}details:not([open]) .body{display:grid}}
"""


def _esc(s) -> str:
    return html.escape(str(s if s is not None else ""), quote=False)


def _br(s) -> str:
    return _esc(s).replace("\r\n", "\n").replace("\n", "<br>")


def _norm_status(st: str) -> str:
    return st if st in STATUS_LABEL else "manual"


def _fname(v) -> str:
    if isinstance(v, dict):
        return str(v.get("name", ""))
    return str(v or "")


def _item_title(r: dict) -> str:
    if r.get("criterion"):
        return str(r["criterion"])
    q = str(r.get("quote") or "").strip().split("\n")[0]
    return q if len(q) <= 46 else q[:45] + "…"


def render(check: dict) -> str:
    """check.json(dict) -> 完整 HTML 字符串（风格B 仪表盘）。"""
    reqs = list(check.get("requirements") or [])
    reds = list(check.get("redlines") or [])
    all_items = [(r, "A", _norm_status(r.get("status"))) for r in reqs]
    all_items += [(r, r.get("layer", "B"), _norm_status(r.get("status"))) for r in reds]

    counts = {k: 0 for k in STATUS_LABEL}
    for _, _, st in all_items:
        counts[st] += 1
    total = len(all_items)
    fail_n, man_n, pass_n, na_n = counts["fail"], counts["manual"], counts["pass"], counts["na"]

    layer_stats = {}
    for layer in LAYER_ORDER:
        c = {k: 0 for k in STATUS_LABEL}
        for _, l, st in all_items:
            if l == layer:
                c[st] += 1
        layer_stats[layer] = c

    project = _esc(check.get("project", ""))
    generated = _esc(str(check.get("generated_at", ""))[:16].replace("T", " "))
    files = check.get("files") or {}
    tender_name = _esc(_fname(files.get("tender")))
    bid_name = _esc(_fname(files.get("bid")))

    def pct(n: int) -> float:
        return 0.0 if not total else round(n * 100 / total, 1)

    stack = (
        f'<span class="fail" style="width:{pct(fail_n)}%"></span>'
        f'<span class="manual" style="width:{pct(man_n)}%"></span>'
        f'<span class="pass" style="width:{pct(pass_n)}%"></span>'
        f'<span class="na" style="width:{pct(na_n)}%"></span>'
    )
    bars = []
    for layer in LAYER_ORDER:
        c = layer_stats[layer]
        t = max(1, sum(c.values()))
        bars.append(
            f'<div class="bar-row"><span>{_esc(LAYER_NAME[layer])}</span><span class="bar-track">'
            f'<i class="fail" style="width:{c["fail"] * 100 / t:.1f}%"></i>'
            f'<i class="manual" style="width:{c["manual"] * 100 / t:.1f}%"></i>'
            f'<i class="pass" style="width:{c["pass"] * 100 / t:.1f}%"></i>'
            f'<i class="na" style="width:{c["na"] * 100 / t:.1f}%"></i>'
            f'</span><span style="text-align:right;color:var(--muted)">{sum(c.values())}</span></div>'
        )
    bars_html = "".join(bars)

    def card(r: dict, layer: str, status: str, open_default: bool = False) -> str:
        body = []
        if r.get("source"):
            body.append('<div class="kv"><span class="k">出处</span><span class="src">' + _esc(r["source"]) + "</span></div>")
        if r.get("criterion"):
            body.append('<div class="kv"><span class="k">核对口径</span><span>' + _esc(r["criterion"]) + "</span></div>")
        if r.get("quote"):
            body.append('<div class="kv"><span class="k">要求原文</span><span class="quote">' + _br(r["quote"]) + "</span></div>")
        if r.get("evidence"):
            body.append('<div class="kv"><span class="k">实测证据</span><span>' + _br(r["evidence"]) + "</span></div>")
        if r.get("finding"):
            body.append('<div class="kv"><span class="k">问题</span><span>' + _esc(r["finding"]) + "</span></div>")
        if r.get("fix"):
            body.append('<div class="kv"><span class="k">整改</span><span class="fixbox"><b>建议改法</b>' + _esc(r["fix"]) + "</span></div>")
        opened = " open" if open_default else ""
        return (
            f'<details class="card {status}"{opened}><summary><span class="idchip">{_esc(r.get("id", ""))}</span>'
            f'<span class="pill {status}">{STATUS_LABEL[status]}</span><span class="title">{_esc(_item_title(r))}</span>'
            f'<span class="src">{_esc(LAYER_NAME.get(layer, layer))}</span></summary>'
            f'<div class="body">{"".join(body)}</div></details>'
        )

    fail_cards = "".join(card(r, l, st, True) for r, l, st in all_items if st == "fail")
    man_cards = "".join(card(r, l, st, True) for r, l, st in all_items if st == "manual")
    req_cards = "".join(card(r, "A", _norm_status(r.get("status"))) for r in reqs)
    red_cards = "".join(card(r, r.get("layer", "B"), _norm_status(r.get("status"))) for r in reds)

    def section_items(items_html: str, desc: str) -> str:
        if items_html:
            return f'<div class="cards">{items_html}</div>'
        return f'<div class="panel" style="color:var(--muted);font-size:13px">无{_esc(desc)}</div>'

    notes_html = "".join(f'<div class="n">{_esc(n)}</div>' for n in (check.get("notes") or []))
    notes_section = (
        f'<section id="notes"><div class="sec-head"><h2>说明</h2></div><div class="notes">{notes_html}</div></section>'
        if notes_html else ""
    )

    nav_items = [
        ("结论", "#overview", ""),
        ("不通过", "#fail", fail_n),
        ("待人工核", "#manual", man_n),
        ("R 格式要求", "#reqs", len(reqs)),
        ("B/C/D 红线", "#reds", len(reds)),
        ("统计", "#stats", total),
    ]
    if notes_html:
        nav_items.append(("说明", "#notes", ""))
    nav_html = "".join(
        f'<a href="{href}"><span>{_esc(t)}</span>' + (f'<span class="cnt">{c}</span>' if c != "" else "") + "</a>"
        for t, href, c in nav_items
    )

    alert = '<div class="alertbar"><strong>存在不通过项，递交前必须处理。</strong> 建议处理全部不通过项与待人工核项后再递交。</div>' if fail_n or man_n else \
        '<div class="alertbar" style="background:var(--pass-bg);color:var(--pass)"><strong>未发现不通过项。</strong> 待人工核项仍须目视确认，不得视为通过。</div>'

    meta_chip = ""
    if tender_name or bid_name:
        meta_chip = (f'<span class="chip" title="招标文件">招标：{tender_name}</span>' if tender_name else "") + \
                    (f'<span class="chip" title="暗标投标文件">暗标：{bid_name}</span>' if bid_name else "")

    body = f"""
<div class="shell" id="top">
  <aside>
    <div class="brand"><i></i>暗标清标格式检查</div>
    <div class="ver">tender-darkbid-inspector v0.1</div>
    <nav>{nav_html}</nav>
    <div class="hint">判定四态：通过 / 不通过 / 待人工核 / 不适用。<br>待人工核 ≠ 通过。<br>每条结论均附招标文件出处。</div>
  </aside>
  <main>
    <div class="top">
      <div><h1>清标检查报告</h1><div class="sub">{project}</div></div>
      <div style="display:flex;gap:8px;flex-wrap:wrap"><span class="chip">共 {total} 项</span><span class="chip">{generated}</span>{meta_chip}</div>
    </div>
    <div id="overview">
      {alert}
      <div class="kpis">
        <div class="kpi fail"><div class="lbl"><span class="dot"></span>不通过</div><div class="val">{fail_n}</div><small>必须整改后复检</small></div>
        <div class="kpi manual"><div class="lbl"><span class="dot"></span>待人工核</div><div class="val">{man_n}</div><small>需目视确认，不等于通过</small></div>
        <div class="kpi pass"><div class="lbl"><span class="dot"></span>通过</div><div class="val">{pass_n}</div><small>有明确实测证据</small></div>
        <div class="kpi na"><div class="lbl"><span class="dot"></span>不适用</div><div class="val">{na_n}</div><small>未涉及对应对象</small></div>
      </div>
      <div class="dash">
        <div class="panel"><h3>总体状态分布</h3><div class="stack">{stack}</div>
          <div class="legend"><span><i style="background:var(--fail)"></i>不通过 {fail_n}</span><span><i style="background:var(--manual)"></i>待人工核 {man_n}</span><span><i style="background:var(--pass)"></i>通过 {pass_n}</span><span><i style="background:var(--na)"></i>不适用 {na_n}</span></div>
        </div>
        <div class="panel"><h3>各层检查分布</h3><div class="bars">{bars_html}</div></div>
      </div>
    </div>
    <section id="fail"><div class="sec-head"><h2>不通过</h2><span class="desc">递交前必须逐项修改</span></div>{section_items(fail_cards, "不通过项")}</section>
    <section id="manual"><div class="sec-head"><h2>待人工核</h2><span class="desc">需目视或人工确认，不得视为通过</span></div>{section_items(man_cards, "待人工核项")}</section>
    <section id="reqs"><div class="sec-head"><h2>逐项检查 · 招标文件格式要求</h2><span class="desc">R 表 · 共 {len(reqs)} 项</span></div>{section_items(req_cards, "格式要求")}</section>
    <section id="reds"><div class="sec-head"><h2>通用红线 · B / C / D</h2><span class="desc">正文身份泄露 · 文件元数据 · 结构齐套 · 共 {len(reds)} 项</span></div>{section_items(red_cards, "红线项")}</section>
    <section id="stats"><div class="sec-head"><h2>统计</h2><span class="desc">层 × 状态</span></div>
      <div class="panel"><div class="bars">{bars_html}</div></div>
    </section>
    {notes_section}
    <footer><span>tender-darkbid-inspector v0.1 · 仅作递交前格式辅助自查，不构成法律意见，不替代评标委员会判定。</span><span>单文件离线可看 · 按 Ctrl+P 可打印</span></footer>
  </main>
</div>"""

    return (
        '<!DOCTYPE html>\n<html lang="zh-CN"><head><meta charset="utf-8">'
        '<meta name="viewport" content="width=device-width,initial-scale=1">'
        f"<title>清标检查报告 · {project}</title><style>{CSS}</style></head><body>{body}</body></html>\n"
    )


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="check.json -> 清标检查报告 HTML（风格B 仪表盘）")
    ap.add_argument("src", help="check.json 路径")
    ap.add_argument("-o", "--output", help="输出 HTML 路径（默认同目录同名 .html）")
    ns = ap.parse_args(argv)
    src = Path(ns.src)
    data = json.loads(src.read_text(encoding="utf-8"))
    dst = Path(ns.output) if ns.output else src.with_suffix(".html")
    dst.write_text(render(data), encoding="utf-8")
    n = len(data.get("requirements") or []) + len(data.get("redlines") or [])
    print(f"已生成 HTML：{dst}（{n} 项）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
