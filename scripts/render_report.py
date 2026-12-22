#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tender-darkbid-inspector · 检查报告渲染器

读取 check.json（schema: tender-darkbid-inspector/report@1），渲染为 Markdown 检查报告。
只做排版与统计，不做判定；判定由 check.json 提供。

用法：
    python render_report.py check.json [-o 清标检查报告.md]
"""
from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime

STATUS_LABEL = {"pass": "通过", "fail": "不通过", "manual": "待人工核", "na": "不适用"}
LAYER_LABEL = {"A": "A 格式版式", "B": "B 正文身份", "C": "C 元数据", "D": "D 结构齐套"}
VALID_STATUS = set(STATUS_LABEL)


def _cell(v) -> str:
    s = "" if v is None else str(v)
    s = s.strip().replace("|", "\\|")
    return s.replace("\r\n", "<br>").replace("\n", "<br>") or "—"


def _norm(items, default_layer=None):
    out = []
    for i, it in enumerate(items or [], 1):
        if not isinstance(it, dict):
            continue
        st = (it.get("status") or "").strip().lower()
        if st not in VALID_STATUS:
            st = "manual"
        out.append({
            "id": it.get("id") or ("X%d" % i),
            "layer": it.get("layer") or default_layer or "",
            "source": it.get("source") or "",
            "quote": it.get("quote") or "",
            "criterion": it.get("criterion") or "",
            "status": st,
            "evidence": it.get("evidence") or "",
            "finding": it.get("finding") or "",
            "fix": it.get("fix") or "",
        })
    return out


def _counts(reqs, reds) -> dict:
    c = {"pass": 0, "fail": 0, "manual": 0, "na": 0}
    for it in reqs + reds:
        c[it["status"]] += 1
    return c


def render(check: dict) -> str:
    reqs = _norm(check.get("requirements"), "A")
    reds = _norm(check.get("redlines"))
    manual_extra = [m for m in (check.get("manual_checks") or []) if isinstance(m, dict)]
    counts = _counts(reqs, reds)
    total = sum(counts.values())

    files = check.get("files") or {}
    tender = (files.get("tender") or {}).get("name") or "—"
    bid = (files.get("bid") or {}).get("name") or "—"
    generated = check.get("generated_at") or datetime.now().astimezone().isoformat(timespec="seconds")
    project = check.get("project") or "未填写"

    fails = [it for it in reqs + reds if it["status"] == "fail"]
    fails.sort(key=lambda x: ({"A": 0, "B": 1, "C": 2, "D": 3}.get(x["layer"], 9), x["id"]))

    L = []
    L.append("# 清标检查报告")
    L.append("")
    L.append("| 项 | 内容 |")
    L.append("|---|---|")
    L.append("| 项目 | %s |" % _cell(project))
    L.append("| 招标文件 | %s |" % _cell(tender))
    L.append("| 暗标投标文件 | %s |" % _cell(bid))
    L.append("| 检查时间 | %s |" % _cell(generated))
    L.append("| 工具 | tender-darkbid-inspector v0.1 |")
    L.append("")

    # ── 结论（先报坏消息）────────────────────────────────────────
    L.append("## 结论")
    L.append("")
    L.append("**不通过 %d 项 · 待人工核 %d 项 · 通过 %d 项 · 不适用 %d 项**（共 %d 项）" % (
        counts["fail"], counts["manual"], counts["pass"], counts["na"], total))
    L.append("")
    if fails:
        high = [it for it in fails if it["layer"] in ("A", "B", "C")]
        L.append("> **存在不通过项，递交前必须处理。**" + (
            " 其中格式版式/身份泄露/元数据类 %d 项须优先修改，修改后建议重新运行本检查。" % len(high)
            if high else " 修改后建议重新运行本检查。"))
    elif counts["manual"]:
        L.append("> 未发现证据明确的不通过项，但仍有 %d 项**待人工核**（待人工核不等于通过），请人工逐项确认后再递交。" % counts["manual"])
    elif total == 0:
        L.append("> 未抽取到可检查项（招标文件未含暗标格式要求且通用红线未生成条目），本报告不构成通过结论。")
    else:
        L.append("> 已检查项均通过；本报告为辅助自查，不替代评标委员会判定与人工复核。")
    L.append("")

    # ── 一、不通过清单 ───────────────────────────────────────────
    L.append("## 一、不通过清单（先处理）")
    L.append("")
    if fails:
        L.append("| 编号 | 层 | 要求 / 依据 | 问题 | 实测证据 | 建议改法 |")
        L.append("|---|---|---|---|---|---|")
        for it in fails:
            basis = _basis(it)
            L.append("| %s | %s | %s | %s | %s | %s |" % (
                _cell(it["id"]), _cell(LAYER_LABEL.get(it["layer"], it["layer"])),
                _cell(basis), _cell(it["finding"]), _cell(it["evidence"]), _cell(it["fix"])))
    else:
        L.append("无。")
    L.append("")

    # ── 二、待人工核清单 ─────────────────────────────────────────
    L.append("## 二、待人工核清单")
    L.append("")
    manual_items = [it for it in reqs + reds if it["status"] == "manual"]
    if manual_items or manual_extra:
        L.append("| 编号 | 检查项 | 原因 | 建议 |")
        L.append("|---|---|---|---|")
        seen = set()
        for it in manual_items:
            seen.add(it["id"])
            L.append("| %s | %s | %s | %s |" % (
                _cell(it["id"]), _cell(_basis(it)), _cell(it["evidence"]), _cell(it["fix"])))
        for i, m in enumerate(manual_extra, 1):
            mid = m.get("id") or ("M%d" % i)
            if mid in seen:
                continue
            L.append("| %s | %s | %s | %s |" % (
                _cell(mid), _cell(m.get("item")), _cell(m.get("reason")), _cell(m.get("suggestion"))))
        L.append("")
        L.append("> 待人工核项须目视/人工确认，**不得视为通过**。")
    else:
        L.append("无。")
    L.append("")

    # ── 三、逐项检查表 ───────────────────────────────────────────
    L.append("## 三、逐项检查表（招标文件格式要求）")
    L.append("")
    if reqs:
        L.append("| 编号 | 条款出处 | 要求原文 | 判定 | 实测 / 证据 | 问题与建议 |")
        L.append("|---|---|---|---|---|---|")
        for it in reqs:
            advice = "；".join(x for x in (it["finding"], it["fix"]) if x)
            L.append("| %s | %s | %s | %s | %s | %s |" % (
                _cell(it["id"]), _cell(it["source"]), _cell(it["quote"]),
                _cell(STATUS_LABEL[it["status"]]), _cell(it["evidence"]), _cell(advice)))
    else:
        L.append("招标文件中未抽取到与暗标格式相关的要求条款。")
    L.append("")

    # ── 四、通用红线 ─────────────────────────────────────────────
    L.append("## 四、通用红线检查（B 正文身份 / C 元数据 / D 结构齐套）")
    L.append("")
    if reds:
        L.append("| 编号 | 层 | 依据 | 判定 | 实测 / 证据 | 问题与建议 |")
        L.append("|---|---|---|---|---|---|")
        for it in reds:
            basis = _basis(it, with_quote=False)
            advice = "；".join(x for x in (it["finding"], it["fix"]) if x)
            L.append("| %s | %s | %s | %s | %s | %s |" % (
                _cell(it["id"]), _cell(LAYER_LABEL.get(it["layer"], it["layer"])),
                _cell(basis), _cell(STATUS_LABEL[it["status"]]), _cell(it["evidence"]), _cell(advice)))
    else:
        L.append("未生成通用红线检查条目。")
    L.append("")

    # ── 五、统计 ─────────────────────────────────────────────────
    L.append("## 五、统计")
    L.append("")
    L.append("| 状态 | 数量 |")
    L.append("|---|---|")
    L.append("| 通过 pass | %d |" % counts["pass"])
    L.append("| **不通过 fail** | **%d** |" % counts["fail"])
    L.append("| 待人工核 manual | %d（待人工核不等于通过） |" % counts["manual"])
    L.append("| 不适用 na | %d |" % counts["na"])
    L.append("")
    layer_stats = {}
    for it in reqs + reds:
        lay = it["layer"] or "其他"
        layer_stats.setdefault(lay, {"pass": 0, "fail": 0, "manual": 0, "na": 0})
        layer_stats[lay][it["status"]] += 1
    if layer_stats:
        L.append("| 层 | 通过 | 不通过 | 待人工核 | 不适用 |")
        L.append("|---|---|---|---|---|")
        for lay in sorted(layer_stats):
            s = layer_stats[lay]
            L.append("| %s | %d | %d | %d | %d |" % (
                _cell(LAYER_LABEL.get(lay, lay)), s["pass"], s["fail"], s["manual"], s["na"]))
        L.append("")

    # ── 六、说明 ─────────────────────────────────────────────────
    L.append("## 六、说明")
    L.append("")
    for n in (check.get("notes") or []):
        L.append("- %s" % str(n).strip())
    L.append("- 本报告为投标文件递交前格式辅助自查，不构成法律意见，不替代评标委员会判定。")
    L.append("- 判定口径以招标文件原文为准；「待人工核」项须人工确认，不得视为通过。")
    L.append("- 本工具不修改投标文件，仅提示问题与整改方向。")
    L.append("")
    return "\n".join(L)


def _basis(it: dict, with_quote: bool = True) -> str:
    parts = []
    if it.get("source"):
        parts.append(it["source"])
    if it.get("quote") and (with_quote or not it.get("source")):
        q = it["quote"]
        parts.append("「%s」" % (q if len(q) <= 60 else q[:60] + "…"))
    if it.get("criterion"):
        parts.append("口径：" + it["criterion"])
    return " ".join(parts) or "—"


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="tender-darkbid-inspector 检查报告渲染器")
    ap.add_argument("check", help="check.json 路径")
    ap.add_argument("-o", "--output", help="输出 Markdown 报告文件；缺省输出到 stdout")
    args = ap.parse_args(argv)

    try:
        with open(args.check, "r", encoding="utf-8") as fh:
            check = json.load(fh)
    except FileNotFoundError:
        print("错误：找不到 %s" % args.check, file=sys.stderr)
        return 2
    except json.JSONDecodeError as exc:
        print("错误：check.json 不是有效 JSON：%s" % exc, file=sys.stderr)
        return 2

    if not isinstance(check, dict):
        print("错误：check.json 顶层应为对象", file=sys.stderr)
        return 2

    md = render(check)
    reqs = _norm(check.get("requirements"), "A")
    reds = _norm(check.get("redlines"))
    c = _counts(reqs, reds)
    summary = "不通过 %d / 待人工核 %d / 通过 %d / 不适用 %d（共 %d 项）" % (
        c["fail"], c["manual"], c["pass"], c["na"], sum(c.values()))

    if args.output:
        with open(args.output, "w", encoding="utf-8") as fh:
            fh.write(md)
        print("已生成报告 %s｜%s" % (args.output, summary))
    else:
        print(md)
        print("\n[统计] %s" % summary, file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
