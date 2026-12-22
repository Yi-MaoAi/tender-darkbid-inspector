#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tender-darkbid-inspector · 文档事实提取器（P1）

只提取客观事实：正文文本、段落样式/字体/字号/行距/对齐、页边距、页眉页脚、
页码域、隐藏文字、修订、批注、内嵌对象、超链接、图片 EXIF、文档属性；
PDF：页数、页面尺寸、字体与嵌入、文档属性、文本层。
不做任何合规判定。

用法：
    python extract.py <文件路径> [-o out.json] [--text out.txt] [--compact]
支持：.docx  .pdf  .txt  .md
仅使用 Python 3 标准库，不联网。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import zipfile
import zlib
from collections import Counter
from datetime import datetime
from xml.etree import ElementTree as ET

SCHEMA = "tender-darkbid-inspector/extract@1"
TOOL = "tender-darkbid-inspector v0.1"

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
CP = "{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}"
DC = "{http://purl.org/dc/elements/1.1/}"
DCTERMS = "{http://purl.org/dc/terms/}"
EP = "{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}"
A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


# ════════════════════════════════════════════════════════════════════
# 通用工具
# ════════════════════════════════════════════════════════════════════

def _sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _now() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def _twips_to_cm(v: str | None) -> float | None:
    if v is None:
        return None
    try:
        return round(int(v) / 567.0, 2)
    except (TypeError, ValueError):
        return None


def _read_zip_xml(zf: zipfile.ZipFile, name: str):
    try:
        data = zf.read(name)
    except KeyError:
        return None
    try:
        return ET.fromstring(data)
    except ET.ParseError:
        return None


# ════════════════════════════════════════════════════════════════════
# DOCX
# ════════════════════════════════════════════════════════════════════

def _rpr_font_size(rpr):
    """从 w:rPr 读取字体（原始值，可能是 theme:xxx）与字号 pt。"""
    font = None
    size = None
    if rpr is None:
        return font, size
    rf = rpr.find(W + "rFonts")
    if rf is not None:
        font = rf.get(W + "eastAsia") or rf.get(W + "ascii") or rf.get(W + "hAnsi")
        if not font:
            theme_attr = rf.get(W + "eastAsiaTheme") or rf.get(W + "asciiTheme") or rf.get(W + "hAnsiTheme")
            if theme_attr:
                font = "theme:" + theme_attr
    sz = rpr.find(W + "sz")
    if sz is not None:
        val = sz.get(W + "val")
        try:
            size = round(int(val) / 2.0, 2)
        except (TypeError, ValueError):
            size = None
    return font, size


def _parse_theme(zf: zipfile.ZipFile) -> dict:
    root = _read_zip_xml(zf, "word/theme/theme1.xml")
    if root is None:
        return {}
    out = {}
    for kind_el, key in ((A_NS + "majorFont", "major"), (A_NS + "minorFont", "minor")):
        el = root.find(".//" + kind_el)
        if el is None:
            continue
        ea = el.find(A_NS + "ea")
        latin = el.find(A_NS + "latin")
        if ea is not None and ea.get("typeface"):
            out[key + "EastAsia"] = ea.get("typeface")
        if latin is not None and latin.get("typeface"):
            out[key + "Latin"] = latin.get("typeface")
            out[key + "HAnsi"] = latin.get("typeface")
    return out


def _resolve_font_name(font: str | None, theme: dict) -> str | None:
    if not font:
        return font
    if font.startswith("theme:"):
        key = font[6:]
        if key in theme:
            return theme[key]
        return "未解析(%s)" % key
    return font


def _parse_styles(zf: zipfile.ZipFile):
    """返回 (docDefaults, styles, default_para_style_id)。"""
    root = _read_zip_xml(zf, "word/styles.xml")
    defaults = {"font": None, "size_pt": None}
    styles = {}
    default_para = None
    if root is None:
        return defaults, styles, default_para
    dd = root.find(W + "docDefaults/" + W + "rPrDefault/" + W + "rPr")
    if dd is not None:
        f, s = _rpr_font_size(dd)
        defaults["font"], defaults["size_pt"] = f, s
    for st in root.findall(W + "style"):
        sid = st.get(W + "styleId")
        if sid is None:
            continue
        nm = st.find(W + "name")
        name = nm.get(W + "val") if nm is not None else sid
        based = st.find(W + "basedOn")
        based_val = based.get(W + "val") if based is not None else None
        rpr = st.find(W + "rPr")
        f, s = _rpr_font_size(rpr)
        ppr = st.find(W + "pPr")
        p_spacing = None
        num_id = None
        ilvl = None
        if ppr is not None:
            sp = ppr.find(W + "spacing")
            if sp is not None:
                p_spacing = {}
                for k in ("line", "lineRule", "before", "after", "beforeLines", "afterLines"):
                    v = sp.get(W + k)
                    if v is not None:
                        p_spacing[k] = v
                if not p_spacing:
                    p_spacing = None
            npr = ppr.find(W + "numPr")
            if npr is not None:
                nid = npr.find(W + "numId")
                il = npr.find(W + "ilvl")
                if nid is not None:
                    try:
                        num_id = int(nid.get(W + "val"))
                    except (TypeError, ValueError):
                        num_id = None
                if il is not None:
                    try:
                        ilvl = int(il.get(W + "val"))
                    except (TypeError, ValueError):
                        ilvl = None
        styles[sid] = {
            "name": name,
            "type": st.get(W + "type") or "paragraph",
            "based_on": based_val,
            "font": f,
            "size_pt": s,
            "p_spacing": p_spacing,
            "num_id": num_id,
            "ilvl": ilvl,
        }
        if (st.get(W + "type") == "paragraph") and st.get(W + "default") in ("1", "true"):
            default_para = sid
    return defaults, styles, default_para


def _resolve_style_para(style_id, styles):
    """沿 basedOn 链解析段落级属性：spacing、numId/ilvl（numId=0 表示显式取消编号）。"""
    out = {"spacing": None, "num_id": None, "ilvl": None}
    seen = set()
    sid = style_id
    while sid and sid not in seen and sid in styles:
        seen.add(sid)
        st = styles[sid]
        if out["spacing"] is None and st.get("p_spacing"):
            out["spacing"] = st["p_spacing"]
        if out["num_id"] is None and st.get("num_id") is not None:
            if st["num_id"] == 0:
                out["num_id"] = -1  # 显式无编号，阻止继续继承
            else:
                out["num_id"] = st["num_id"]
                out["ilvl"] = st.get("ilvl")
        sid = st["based_on"]
    if out["num_id"] == -1:
        out["num_id"] = None
        out["ilvl"] = None
    return out


def _parse_numbering(zf: zipfile.ZipFile) -> dict:
    """解析 word/numbering.xml：numId -> {ilvl: {num_fmt, lvl_text}}。"""
    root = _read_zip_xml(zf, "word/numbering.xml")
    if root is None:
        return {}
    abstracts = {}
    for an in root.findall(W + "abstractNum"):
        aid = an.get(W + "abstractNumId")
        if aid is None:
            continue
        lvls = {}
        for lv in an.findall(W + "lvl"):
            try:
                il = int(lv.get(W + "ilvl") or 0)
            except ValueError:
                il = 0
            nf = lv.find(W + "numFmt")
            lt = lv.find(W + "lvlText")
            ps = lv.find(W + "pStyle")
            lvls[il] = {
                "num_fmt": nf.get(W + "val") if nf is not None else None,
                "lvl_text": lt.get(W + "val") if lt is not None else None,
                "p_style": ps.get(W + "val") if ps is not None else None,
            }
        abstracts[aid] = lvls
    nums = {}
    for num in root.findall(W + "num"):
        nid = num.get(W + "numId")
        an = num.find(W + "abstractNumId")
        if nid is None or an is None:
            continue
        try:
            nums[int(nid)] = abstracts.get(an.get(W + "val"), {})
        except ValueError:
            continue
    return nums


def _resolve_style(style_id, styles, defaults, theme):
    font = None
    size = None
    seen = set()
    sid = style_id
    while sid and sid not in seen and sid in styles:
        seen.add(sid)
        st = styles[sid]
        if font is None and st["font"]:
            font = _resolve_font_name(st["font"], theme)
        if size is None and st["size_pt"] is not None:
            size = st["size_pt"]
        sid = st["based_on"]
    if font is None and defaults["font"]:
        font = _resolve_font_name(defaults["font"], theme)
    if size is None:
        size = defaults["size_pt"]
    return font, size


def _parse_docx_props(zf: zipfile.ZipFile):
    meta = {}
    core = _read_zip_xml(zf, "docProps/core.xml")
    if core is not None:
        def g(tag, ns):
            el = core.find(ns + tag)
            if el is not None and el.text:
                return el.text.strip()
            return None

        meta["author"] = g("creator", DC)
        meta["last_modified_by"] = g("lastModifiedBy", CP)
        meta["title"] = g("title", DC)
        meta["subject"] = g("subject", DC)
        meta["description"] = g("description", DC)
        meta["keywords"] = g("keywords", CP)
        meta["category"] = g("category", CP)
        meta["created"] = g("created", DCTERMS)
        meta["modified"] = g("modified", DCTERMS)
        meta["revision"] = g("revision", CP)
    app = _read_zip_xml(zf, "docProps/app.xml")
    app_pages = None
    if app is not None:
        def ga(tag):
            el = app.find(EP + tag)
            if el is not None and el.text:
                return el.text.strip()
            return None

        meta["company"] = ga("Company")
        meta["manager"] = ga("Manager")
        meta["application"] = ga("Application")
        meta["app_version"] = ga("AppVersion")
        pg = ga("Pages")
        if pg:
            try:
                app_pages = int(pg)
            except ValueError:
                app_pages = None
    return {k: v for k, v in meta.items() if v}, app_pages


def _docx_part_text(root) -> str:
    parts = []
    for el in root.iter():
        if el.tag == W + "t":
            parts.append(el.text or "")
        elif el.tag == W + "tab":
            parts.append("\t")
        elif el.tag in (W + "br", W + "cr"):
            parts.append("\n")
    return "".join(parts).strip()


def _part_has_page_field(root) -> bool:
    for el in root.iter():
        if el.tag == W + "instrText" and el.text and re.search(r"\bPAGE\b", el.text, re.I):
            return True
        if el.tag == W + "fldSimple":
            instr = el.get(W + "instr") or ""
            if re.search(r"\bPAGE\b", instr, re.I):
                return True
    return False


def _parse_docx(data: bytes):
    """解析 .docx 字节，返回 (docx_dict, metadata, app_pages, warnings, text)。"""
    warnings: list[str] = []
    import io
    zf = zipfile.ZipFile(io.BytesIO(data))
    names = set(zf.namelist())
    theme = _parse_theme(zf)
    defaults, styles, default_para = _parse_styles(zf)
    meta, app_pages = _parse_docx_props(zf)

    doc = _read_zip_xml(zf, "word/document.xml")
    if doc is None:
        return {}, meta, app_pages, ["word/document.xml 缺失或无法解析（可能不是有效 docx）"], ""

    body = doc.find(W + "body")
    if body is None:
        body = doc

    # ── 节/页面设置 ──────────────────────────────────────────────
    sections = list(body.iter(W + "sectPr"))
    page_setup = None
    if sections:
        if len(sections) > 1:
            warnings.append("文档含 %d 个节，页边距/纸张可能不同，page_setup 取最后一节" % len(sections))
        sect = sections[-1]
        pg_sz = sect.find(W + "pgSz")
        pg_mar = sect.find(W + "pgMar")
        w_tw = pg_sz.get(W + "w") if pg_sz is not None else None
        h_tw = pg_sz.get(W + "h") if pg_sz is not None else None
        width_cm = _twips_to_cm(w_tw)
        height_cm = _twips_to_cm(h_tw)
        orient = None
        if pg_sz is not None:
            orient = pg_sz.get(W + "orient")
        if not orient and width_cm and height_cm:
            orient = "landscape" if width_cm > height_cm else "portrait"
        paper = "未知"
        if width_cm and height_cm:
            dims = sorted([round(width_cm, 1), round(height_cm, 1)])
            if abs(dims[0] - 21.0) <= 0.3 and abs(dims[1] - 29.7) <= 0.3:
                paper = "A4"
            elif abs(dims[0] - 21.6) <= 0.3 and abs(dims[1] - 27.9) <= 0.3:
                paper = "Letter"
            elif abs(dims[0] - 18.4) <= 0.3 and abs(dims[1] - 26.0) <= 0.3:
                paper = "B5"
            else:
                paper = "自定义"
        margins = {}
        if pg_mar is not None:
            for k in ("top", "bottom", "left", "right", "header", "footer", "gutter"):
                v = _twips_to_cm(pg_mar.get(W + k))
                if v is not None:
                    margins[k] = v
        page_setup = {
            "paper": paper,
            "width_cm": width_cm,
            "height_cm": height_cm,
            "orientation": orient or "portrait",
            "margins_cm": margins,
            "sections": len(sections),
        }

    # ── 段落遍历 ────────────────────────────────────────────────
    paragraphs = []
    texts = []
    hidden = []
    headings = []
    rev = {"insertions": 0, "deletions": 0, "format_changes": 0, "samples": []}
    fonts_all, sizes_all = Counter(), Counter()
    fonts_body, sizes_body = Counter(), Counter()
    align_count, line_count = Counter(), Counter()
    color_count, before_count, after_count = Counter(), Counter(), Counter()
    italic_paras = underline_paras = numbered_paras = 0
    numbering_defs = _parse_numbering(zf)
    p_index = 0

    for p in body.iter(W + "p"):
        pPr = p.find(W + "pPr")
        style_id = None
        align = None
        outline = None
        para_line = None
        para_rule = None
        para_before = None
        para_after = None
        para_num = None
        para_ilvl = None
        if pPr is not None:
            ps = pPr.find(W + "pStyle")
            if ps is not None:
                style_id = ps.get(W + "val")
            jc = pPr.find(W + "jc")
            if jc is not None:
                align = jc.get(W + "val")
            sp = pPr.find(W + "spacing")
            if sp is not None:
                line = sp.get(W + "line")
                para_rule = sp.get(W + "lineRule")
                if line:
                    try:
                        para_line = int(line)
                    except ValueError:
                        para_line = None
                for attr in ("before", "after"):
                    v = sp.get(W + attr)
                    if v is not None:
                        try:
                            val = round(int(v) / 20.0, 2)
                        except ValueError:
                            val = None
                        if attr == "before":
                            para_before = val
                        else:
                            para_after = val
            npr = pPr.find(W + "numPr")
            if npr is not None:
                nid = npr.find(W + "numId")
                il = npr.find(W + "ilvl")
                if nid is not None:
                    try:
                        para_num = int(nid.get(W + "val"))
                    except ValueError:
                        para_num = None
                if il is not None:
                    try:
                        para_ilvl = int(il.get(W + "val"))
                    except ValueError:
                        para_ilvl = None
            ol = pPr.find(W + "outlineLvl")
            if ol is not None:
                try:
                    outline = int(ol.get(W + "val")) + 1
                except (TypeError, ValueError):
                    outline = None

        style_name = styles.get(style_id, {}).get("name") if style_id else None
        style_font, style_size = _resolve_style(style_id or default_para, styles, defaults, theme)
        style_para = _resolve_style_para(style_id or default_para, styles)

        # 行距：段落显式 → 样式定义 → 未指定；记录来源
        line_spacing = None
        line_source = None
        eff_line, eff_rule = para_line, para_rule
        if eff_line is None and style_para["spacing"]:
            sl = style_para["spacing"].get("line")
            if sl:
                try:
                    eff_line = int(sl)
                    eff_rule = style_para["spacing"].get("lineRule")
                    line_source = "style"
                except ValueError:
                    eff_line = None
        if eff_line is not None:
            if eff_rule in (None, "auto"):
                line_spacing = {"rule": "auto", "value": round(eff_line / 240.0, 2)}
            else:
                line_spacing = {"rule": eff_rule, "value_pt": round(eff_line / 20.0, 2)}
            if line_source is None:
                line_source = "paragraph"

        # 段前/段后（段落显式 → 样式定义）
        before_pt, after_pt = para_before, para_after
        if style_para["spacing"]:
            if before_pt is None:
                sb = style_para["spacing"].get("before")
                if sb is not None:
                    try:
                        before_pt = round(int(sb) / 20.0, 2)
                    except ValueError:
                        pass
            if after_pt is None:
                sa = style_para["spacing"].get("after")
                if sa is not None:
                    try:
                        after_pt = round(int(sa) / 20.0, 2)
                    except ValueError:
                        pass

        # 自动编号（段落 numPr 优先 → 样式 numPr → 按 lvl.pStyle 映射定位级别）
        num_id = para_num if para_num is not None else style_para["num_id"]
        ilvl = para_ilvl if para_ilvl is not None else style_para["ilvl"]
        if num_id == 0:
            num_id = None
        numbering = None
        if num_id:
            lvls = numbering_defs.get(num_id, {})
            if ilvl is None:
                cur_style = style_id or default_para
                for il_i, d in lvls.items():
                    if d.get("p_style") and d["p_style"] == cur_style:
                        ilvl = il_i
                        break
            if ilvl is None:
                ilvl = 0
            lvl_def = lvls.get(ilvl)
            numbering = {
                "num_id": num_id, "ilvl": ilvl,
                "num_fmt": lvl_def.get("num_fmt") if lvl_def else None,
                "lvl_text": lvl_def.get("lvl_text") if lvl_def else None,
            }

        # 文本与 run 属性
        parts = []
        run_fonts, run_sizes = [], []
        hide_parts = []
        has_hidden = False
        p_italic = False
        p_underline = False
        p_colors: list[str] = []
        for r in p.iter(W + "r"):
            rPr = r.find(W + "rPr")
            vanish = False
            rf = rs = None
            r_italic = False
            r_underline = False
            r_color = None
            if rPr is not None:
                vanish = rPr.find(W + "vanish") is not None
                rf, rs = _rpr_font_size(rPr)
                ie = rPr.find(W + "i")
                if ie is not None and (ie.get(W + "val") not in ("0", "false")):
                    r_italic = True
                ue = rPr.find(W + "u")
                if ue is not None and (ue.get(W + "val") not in (None, "none", "0")):
                    r_underline = True
                ce = rPr.find(W + "color")
                if ce is not None:
                    r_color = ce.get(W + "val")
                    if not r_color and ce.get(W + "themeColor"):
                        r_color = "theme:" + ce.get(W + "themeColor")
            rtxt = "".join((t.text or "") for t in r if t.tag == W + "t")
            if vanish and rtxt.strip():
                has_hidden = True
                hide_parts.append(rtxt)
            if rtxt:
                run_fonts.append(_resolve_font_name(rf, theme) if rf else None)
                run_sizes.append(rs)
                if r_italic:
                    p_italic = True
                if r_underline:
                    p_underline = True
                if r_color:
                    p_colors.append(r_color)
        for el in p.iter():
            if el.tag == W + "t":
                parts.append(el.text or "")
            elif el.tag == W + "tab":
                parts.append("\t")
            elif el.tag in (W + "br", W + "cr"):
                parts.append("\n")
        ptext = "".join(parts).strip()

        # 修订统计
        for ins in p.iter(W + "ins"):
            rev["insertions"] += 1
            t = "".join((x.text or "") for x in ins.iter(W + "t")).strip()
            if t and len(rev["samples"]) < 20:
                rev["samples"].append({"type": "insert", "text": t[:80]})
        for d in p.iter(W + "del"):
            rev["deletions"] += 1
            t = "".join((x.text or "") for x in d.iter(W + "delText")).strip()
            if t and len(rev["samples"]) < 20:
                rev["samples"].append({"type": "delete", "text": t[:80]})
        rev["format_changes"] += sum(1 for _ in p.iter(W + "rPrChange"))
        rev["format_changes"] += sum(1 for _ in p.iter(W + "pPrChange"))

        if not ptext:
            continue
        p_index += 1

        # 有效字体/字号
        eff_fonts = [f if f else style_font for f in run_fonts] or ([style_font] if style_font else [])
        eff_fonts = [f or "未指定" for f in eff_fonts]
        eff_sizes = [s if s is not None else style_size for s in run_sizes] or ([style_size] if style_size is not None else [])
        eff_sizes = [s for s in eff_sizes if s is not None]
        p_font = Counter(eff_fonts).most_common(1)[0][0] if eff_fonts else "未指定"
        p_size = Counter(eff_sizes).most_common(1)[0][0] if eff_sizes else None

        is_heading = outline is not None
        if style_name and (style_name.lower().startswith("heading") or "标题" in style_name):
            is_heading = True
        if is_heading:
            lvl = outline
            if lvl is None and style_name:
                m = re.search(r"(\d+)", style_name)
                lvl = int(m.group(1)) if m else 1
            headings.append({"level": lvl or 1, "text": ptext[:120], "numbering": numbering})

        # 统计
        fonts_all[p_font] += 1
        sizes_all[str(p_size) if p_size is not None else "未指定"] += 1
        if not is_heading:
            fonts_body[p_font] += 1
            sizes_body[str(p_size) if p_size is not None else "未指定"] += 1
        align_count[align or "未指定(继承)"] += 1
        if line_spacing:
            if line_spacing["rule"] == "auto":
                line_count["%s倍" % line_spacing["value"]] += 1
            else:
                line_count["%s %spt" % (line_spacing["rule"], line_spacing["value_pt"])] += 1
        else:
            line_count["未指定(继承)"] += 1
        if p_italic:
            italic_paras += 1
        if p_underline:
            underline_paras += 1
        for c_hex in p_colors:
            color_count[c_hex] += 1
        if before_pt is not None:
            before_count[str(before_pt)] += 1
        if after_pt is not None:
            after_count[str(after_pt)] += 1
        if numbering:
            numbered_paras += 1

        if has_hidden:
            hidden.append({"paragraph": p_index, "text": "".join(hide_parts).strip()[:200]})

        paragraphs.append({
            "index": p_index,
            "style": style_name or ("默认" if style_id is None else style_id),
            "text": ptext[:200],
            "font": p_font,
            "size_pt": p_size,
            "align": align or "未指定(继承)",
            "line_spacing": line_spacing,
            "line_spacing_source": line_source,
            "before_pt": before_pt,
            "after_pt": after_pt,
            "italic": p_italic,
            "underline": p_underline,
            "colors": sorted(set(p_colors)) if p_colors else [],
            "numbering": numbering,
            "heading": is_heading,
            "hidden": has_hidden,
        })
        texts.append(ptext)

    # ── 页眉页脚 ────────────────────────────────────────────────
    headers, footers = [], []
    has_page_field = False
    for nm in sorted(names):
        if re.match(r"word/header\d*\.xml$", nm):
            root = _read_zip_xml(zf, nm)
            if root is None:
                continue
            hf = _part_has_page_field(root)
            headers.append({"file": nm, "text": _docx_part_text(root), "has_page_field": hf})
            has_page_field = has_page_field or hf
        elif re.match(r"word/footer\d*\.xml$", nm):
            root = _read_zip_xml(zf, nm)
            if root is None:
                continue
            hf = _part_has_page_field(root)
            footers.append({"file": nm, "text": _docx_part_text(root), "has_page_field": hf})
            has_page_field = has_page_field or hf
    headers.sort(key=lambda x: (len(x["file"]), x["file"]))
    footers.sort(key=lambda x: (len(x["file"]), x["file"]))

    # ── 批注 ─────────────────────────────────────────────────────
    comments = []
    c_root = _read_zip_xml(zf, "word/comments.xml")
    if c_root is not None:
        for c in c_root.findall(W + "comment"):
            comments.append({
                "author": c.get(W + "author") or "",
                "text": _docx_part_text(c)[:200],
            })

    # ── 超链接 ────────────────────────────────────────────────────
    links = []
    rels = _read_zip_xml(zf, "word/_rels/document.xml.rels")
    if rels is not None:
        for rel in rels:
            if (rel.get("TargetMode") == "External") or ((rel.get("Type") or "").endswith("/hyperlink")):
                t = rel.get("Target")
                if t:
                    links.append({"url": t})

    # ── 内嵌对象 / 图片 / 字体表 ───────────────────────────────────
    embedded = [{"name": nm.split("/", 1)[-1]} for nm in sorted(names) if nm.startswith("word/embeddings/")]
    images = []
    for nm in sorted(names):
        if nm.startswith("word/media/"):
            entry = {"name": nm.split("/", 1)[-1], "exif": {}}
            low = nm.lower()
            if low.endswith((".jpeg", ".jpg")):
                try:
                    entry["exif"] = jpeg_exif(zf.read(nm))
                except Exception:
                    pass
            images.append(entry)

    font_table = []
    ft = _read_zip_xml(zf, "word/fontTable.xml")
    if ft is not None:
        for f in ft.findall(W + "font"):
            n = f.get(W + "name")
            if n:
                font_table.append(n)

    docx = {
        "page_setup": page_setup,
        "style_defaults": {
            "font": _resolve_font_name(defaults["font"], theme) if defaults["font"] else None,
            "size_pt": defaults["size_pt"],
            "default_paragraph_style": styles.get(default_para, {}).get("name") if default_para else None,
        },
        "stats": {
            "paragraphs": len(paragraphs),
            "fonts": dict(fonts_all),
            "sizes_pt": dict(sizes_all),
            "body_fonts": dict(fonts_body),
            "body_sizes_pt": dict(sizes_body),
            "align": dict(align_count),
            "line_spacing": dict(line_count),
            "italic_paragraphs": italic_paras,
            "underline_paragraphs": underline_paras,
            "colors": dict(color_count),
            "spacing_before_pt": dict(before_count),
            "spacing_after_pt": dict(after_count),
            "numbered_paragraphs": numbered_paras,
            "tables": sum(1 for _ in body.iter(W + "tbl")),
            "explicit_page_breaks": sum(
                1 for br in body.iter(W + "br")
                if (br.get(W + "type") or "").lower() == "page"
            ),
            "rendered_page_breaks": sum(1 for _ in body.iter(W + "lastRenderedPageBreak")),
            "page_break_before": sum(
                1 for el in body.iter(W + "pageBreakBefore")
                if (el.get(W + "val") or "true").lower() not in ("0", "false", "off")
            ),
        },
        "paragraphs": paragraphs,
        "headers": headers,
        "footers": footers,
        "has_page_number_field": has_page_field,
        "headings": headings,
        "hidden_text": hidden,
        "revisions": rev,
        "comments": comments,
        "embedded_objects": embedded,
        "links": links,
        "images": images,
        "font_table": font_table[:50],
        "page_count_estimates": {
            "app_pages": app_pages,
            "note": "来自 docProps/app.xml，可能为旧值，需在 Word 中确认",
        },
    }

    full_parts = list(texts)
    for h in headers:
        if h["text"]:
            full_parts.append("【页眉】" + h["text"])
    for f in footers:
        if f["text"]:
            full_parts.append("【页脚】" + f["text"])
    for c in comments:
        if c["text"]:
            full_parts.append("【批注】" + c["text"])
    for h in hidden:
        full_parts.append("【隐藏文字】" + h["text"])

    return docx, meta, app_pages, warnings, "\n".join(texts), "\n".join(full_parts)


# ════════════════════════════════════════════════════════════════════
# JPEG EXIF（最小解析：IFD0 + ExifIFD 常见文本标签）
# ════════════════════════════════════════════════════════════════════

_EXIF_TAGS_IFD0 = {
    0x010E: "image_description", 0x010F: "make", 0x0110: "model",
    0x0131: "software", 0x013B: "artist", 0x8298: "copyright",
}
_EXIF_TAGS_EXIF = {
    0x9003: "datetime_original", 0x9286: "user_comment",
    0xA430: "camera_owner", 0xA431: "body_serial", 0xA434: "lens_model",
}


def jpeg_exif(data: bytes) -> dict:
    """提取 JPEG 的 EXIF 文本标签；失败返回 {}。"""
    if not data.startswith(b"\xff\xd8"):
        return {}
    i = 2
    n = len(data)
    tiff = None
    while i + 4 <= n:
        if data[i] != 0xFF:
            i += 1
            continue
        marker = data[i + 1]
        if marker == 0xD8 or marker == 0x01 or 0xD0 <= marker <= 0xD7:
            i += 2
            continue
        if marker == 0xD9 or marker == 0xDA:
            break
        seg_len = int.from_bytes(data[i + 2:i + 4], "big")
        seg = data[i + 4:i + 2 + seg_len]
        if marker == 0xE1 and seg[:6] == b"Exif\x00\x00":
            tiff = seg[6:]
            break
        i += 2 + seg_len
    if not tiff or len(tiff) < 8:
        return {}

    endian = tiff[:2]
    if endian == b"II":
        bo = "little"
    elif endian == b"MM":
        bo = "big"
    else:
        return {}

    def u16(off):
        return int.from_bytes(tiff[off:off + 2], bo)

    def u32(off):
        return int.from_bytes(tiff[off:off + 4], bo)

    if u16(2) != 42:
        return {}
    ifd0 = u32(4)

    TYPE_SIZE = {1: 1, 2: 1, 3: 2, 4: 4, 5: 8, 7: 1, 9: 4, 10: 8}

    def read_value(typ, count, val_off_field):
        size = TYPE_SIZE.get(typ, 1)
        total = size * count
        if total <= 4:
            raw = tiff[val_off_field:val_off_field + total]
        else:
            off = u32(val_off_field)
            raw = tiff[off:off + total]
        if typ == 2:  # ASCII
            return raw.split(b"\x00", 1)[0].decode("utf-8", "replace").strip()
        if typ == 7:  # undefined (UserComment): 8 字节编码头
            b = raw
            if b[:8] in (b"ASCII\x00\x00\x00", b"UNICODE\x00"):
                b = b[8:]
            return b.decode("utf-16-be" if raw[:8] == b"UNICODE\x00" else "utf-8", "replace").strip("\x00 ").strip()
        return None

    def parse_ifd(offset, tag_map, out, depth=0):
        if offset <= 0 or offset + 2 > len(tiff) or depth > 1:
            return
        count = u16(offset)
        p = offset + 2
        for _ in range(count):
            if p + 12 > len(tiff):
                break
            tag = u16(p)
            typ = u16(p + 2)
            cnt = u32(p + 4)
            if tag in tag_map and typ in (2, 7) and cnt < 2048:
                try:
                    val = read_value(typ, cnt, p + 8)
                except Exception:
                    val = None
                if val:
                    out[tag_map[tag]] = val
            if tag == 0x8769 and depth == 0:
                try:
                    parse_ifd(u32(p + 8), _EXIF_TAGS_EXIF, out, depth + 1)
                except Exception:
                    pass
            p += 12

    out = {}
    try:
        parse_ifd(ifd0, _EXIF_TAGS_IFD0, out)
    except Exception:
        return {}
    return out


# ════════════════════════════════════════════════════════════════════
# DOC（旧版 Word 97-2003 OLE 复合文档：文本 + 分节文本 + 摘要属性）
# 说明：仅能提取文本与文档属性；字体/字号/页边距等版式无法解析。
# ════════════════════════════════════════════════════════════════════

_CFB_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_CFB_END = 0xFFFFFFFE
_CFB_FREE = 0xFFFFFFFF


class _CFB:
    """Compound File Binary（OLE2）最小只读解析。"""

    def __init__(self, data: bytes):
        if data[:8] != _CFB_MAGIC:
            raise ValueError("不是 OLE 复合文档")
        self.data = data

        def u16(off):
            return int.from_bytes(data[off:off + 2], "little")

        def u32(off):
            return int.from_bytes(data[off:off + 4], "little")

        self.sector_size = 1 << u16(30)
        self.mini_sector_size = 1 << u16(32)
        n_fat = u32(44)
        dir_start = u32(48)
        self.mini_cutoff = u32(56)
        minifat_start = u32(60)
        first_difat = u32(68)
        n_difat = u32(72)

        difat = [u32(76 + 4 * i) for i in range(109)]
        difat = [x for x in difat if x != _CFB_FREE]
        s = first_difat
        guard = 0
        while s not in (_CFB_FREE, _CFB_END) and guard < 1000:
            sec = self._sector(s)
            if len(sec) < self.sector_size:
                break
            ents = [int.from_bytes(sec[4 * i:4 * i + 4], "little")
                    for i in range(self.sector_size // 4)]
            difat.extend(x for x in ents[:-1] if x != _CFB_FREE)
            s = ents[-1]
            guard += 1

        fat = []
        for fs in difat[:n_fat if n_fat else len(difat)]:
            sec = self._sector(fs)
            for i in range(len(sec) // 4):
                fat.append(int.from_bytes(sec[4 * i:4 * i + 4], "little"))
        self.fat = fat

        dir_bytes = self._read_chain(dir_start)
        self.entries = []
        for i in range(0, len(dir_bytes) - 127, 128):
            e = dir_bytes[i:i + 128]
            name_len = int.from_bytes(e[64:66], "little")
            name = ""
            if 2 <= name_len <= 64:
                name = e[:name_len - 2].decode("utf-16-le", "replace")
            typ = e[66]
            start = int.from_bytes(e[116:120], "little")
            size = int.from_bytes(e[120:128], "little") & 0xFFFFFFFF
            self.entries.append({"name": name, "type": typ, "start": start, "size": size})

        root = self.entries[0] if self.entries else {"start": _CFB_END, "size": 0}
        self.ministream_start = root["start"]
        self.ministream_size = root["size"]

        self.minifat = []
        s = minifat_start
        guard = 0
        while s not in (_CFB_FREE, _CFB_END) and s < len(fat) and guard < 1000:
            sec = self._sector(s)
            if len(sec) < self.sector_size:
                break
            for i in range(self.sector_size // 4):
                self.minifat.append(int.from_bytes(sec[4 * i:4 * i + 4], "little"))
            s = fat[s]
            guard += 1

    def _sector(self, n):
        off = (n + 1) * self.sector_size
        return self.data[off:off + self.sector_size]

    def _read_chain(self, start, max_len=None):
        out = bytearray()
        s = start
        seen = set()
        while s not in (_CFB_END, _CFB_FREE) and s < len(self.fat) and s not in seen:
            seen.add(s)
            out += self._sector(s)
            s = self.fat[s]
            if max_len and len(out) >= max_len:
                break
        return bytes(out[:max_len] if max_len else out)

    def _read_mini(self, start, size):
        mini = self._read_chain(self.ministream_start, self.ministream_size)
        out = bytearray()
        s = start
        seen = set()
        while s not in (_CFB_END, _CFB_FREE) and s < len(self.minifat) and s not in seen:
            seen.add(s)
            off = s * self.mini_sector_size
            out += mini[off:off + self.mini_sector_size]
            s = self.minifat[s]
        return bytes(out[:size])

    def get_stream(self, name):
        for e in self.entries:
            if e["type"] == 2 and e["name"] == name:
                if e["size"] < self.mini_cutoff and self.ministream_start != _CFB_END:
                    return self._read_mini(e["start"], e["size"])
                return self._read_chain(e["start"], e["size"])
        return None


def _ole_ps(data: bytes) -> dict:
    """解析 OLE 属性集（SummaryInformation / DocumentSummaryInformation）。"""
    if not data or len(data) < 48:
        return {}
    if int.from_bytes(data[0:2], "little") != 0xFFFE:
        return {}
    num_sets = int.from_bytes(data[24:28], "little")
    if num_sets < 1 or num_sets > 8:
        return {}
    out = {}
    for si in range(num_sets):
        base = 28 + 20 * si
        if base + 4 > len(data):
            break
        sec_off = int.from_bytes(data[base + 16:base + 20], "little")
        if sec_off + 8 > len(data):
            continue
        count = int.from_bytes(data[sec_off + 4:sec_off + 8], "little")
        if count > 500:
            continue
        for i in range(count):
            ent = sec_off + 8 + 8 * i
            if ent + 8 > len(data):
                break
            pid = int.from_bytes(data[ent:ent + 4], "little")
            rel = int.from_bytes(data[ent + 4:ent + 8], "little")
            off = sec_off + rel
            if off + 4 > len(data):
                continue
            typ = int.from_bytes(data[off:off + 4], "little") & 0xFFFF
            try:
                if typ == 30:  # VT_LPSTR
                    n = int.from_bytes(data[off + 4:off + 8], "little")
                    raw = data[off + 8:off + 8 + max(0, n - 1)]
                    try:
                        val = raw.decode("gbk")
                    except UnicodeDecodeError:
                        val = raw.decode("cp1252", "replace")
                    out.setdefault(pid, val.strip("\x00").strip())
                elif typ == 31:  # VT_LPWSTR
                    n = int.from_bytes(data[off + 4:off + 8], "little")
                    val = data[off + 8:off + 8 + 2 * n].decode("utf-16-le", "replace")
                    out.setdefault(pid, val.replace("\x00", "").strip())
                elif typ == 64:  # VT_FILETIME
                    ft = int.from_bytes(data[off + 4:off + 12], "little")
                    if ft > 116444736000000000:
                        ts = ft / 10000000.0 - 11644473600.0
                        out.setdefault(pid, datetime.fromtimestamp(ts).astimezone().isoformat(timespec="seconds"))
                elif typ == 3:  # VT_I4
                    out.setdefault(pid, int.from_bytes(data[off + 4:off + 8], "little", signed=True))
            except Exception:
                continue
    return out


def _clean_doc_field_text(s: str) -> str:
    """去掉域代码（\\x13…\\x14），保留域结果（\\x14…\\x15）；转换段落符。"""
    out = []
    depth = 0
    for ch in s:
        if ch == "\x13":
            depth += 1
            continue
        if ch == "\x14":
            if depth > 0:
                depth -= 1
            continue
        if ch == "\x15":
            continue
        if depth > 0:
            continue
        if ch in ("\r",):
            out.append("\n")
        elif ch == "\x07":
            out.append("\t")
        elif ch in ("\x0b", "\x0c"):
            out.append("\n")
        elif ord(ch) < 0x20 and ch not in ("\n", "\t"):
            continue
        else:
            out.append(ch)
    text = "".join(out)
    lines = [ln.strip() for ln in text.split("\n")]
    return "\n".join(ln for ln in lines if ln)


def _parse_doc(data: bytes):
    """解析 .doc 返回 (doc_dict, metadata, warnings, text, full_text)。"""
    warnings: list[str] = []
    cfb = _CFB(data)
    wd = cfb.get_stream("WordDocument")
    if not wd or len(wd) < 0x1B0:
        return {}, {}, ["WordDocument 流缺失或过短，无法解析"], "", ""
    flags = int.from_bytes(wd[0x0A:0x0C], "little")
    tbl_name = "1Table" if (flags & 0x0200) else "0Table"
    tbl = cfb.get_stream(tbl_name)
    if not tbl:
        tbl = cfb.get_stream("1Table") or cfb.get_stream("0Table") or b""

    fc_clx = int.from_bytes(wd[0x01A2:0x01A6], "little")
    lcb_clx = int.from_bytes(wd[0x01A6:0x01AA], "little")
    ccp_text = int.from_bytes(wd[0x4C:0x50], "little")
    ccp_ftn = int.from_bytes(wd[0x50:0x54], "little")
    ccp_hdd = int.from_bytes(wd[0x54:0x58], "little")
    ccp_mcr = int.from_bytes(wd[0x58:0x5C], "little")
    ccp_atn = int.from_bytes(wd[0x5C:0x60], "little")
    ccp_edn = int.from_bytes(wd[0x60:0x64], "little")
    ccp_txbx = int.from_bytes(wd[0x64:0x68], "little")

    clx = tbl[fc_clx:fc_clx + lcb_clx]
    i = 0
    while i < len(clx) and clx[i] == 1:
        cb = int.from_bytes(clx[i + 1:i + 3], "little")
        i += 3 + cb
    pieces = []
    if i < len(clx) and clx[i] == 2:
        lcb = int.from_bytes(clx[i + 1:i + 5], "little")
        plc = clx[i + 5:i + 5 + lcb]
        n = (len(plc) - 4) // 12
        if n > 0:
            cps = [int.from_bytes(plc[4 * j:4 * j + 4], "little") for j in range(n + 1)]
            pcd_base = 4 * (n + 1)
            for k in range(n):
                pcd = plc[pcd_base + 8 * k:pcd_base + 8 * k + 8]
                fc_raw = int.from_bytes(pcd[2:6], "little")
                compressed = bool(fc_raw & 0x40000000)
                fc = fc_raw & 0x3FFFFFFF
                pieces.append((cps[k], cps[k + 1], fc, compressed))
    if not pieces:
        warnings.append("未能解析到 Word 分片表（Piece Table），文本提取失败")

    def build_raw(cp_from: int, cp_to: int) -> str:
        if cp_to <= cp_from:
            return ""
        parts = []
        for cp_s, cp_e, fc, compressed in pieces:
            lo, hi = max(cp_s, cp_from), min(cp_e, cp_to)
            if hi <= lo:
                continue
            skip = lo - cp_s
            cnt = hi - lo
            if compressed:
                start = fc // 2 + skip
                parts.append(wd[start:start + cnt].decode("cp1252", "replace"))
            else:
                start = fc + skip * 2
                parts.append(wd[start:start + cnt * 2].decode("utf-16-le", "replace"))
        return "".join(parts)

    def build(cp_from: int, cp_to: int) -> str:
        return _clean_doc_field_text(build_raw(cp_from, cp_to))

    main_raw = build_raw(0, ccp_text)
    picture_chars = main_raw.count("\x01") + main_raw.count("\x08")
    page_break_chars = main_raw.count("\x0c")
    main_text = build(0, ccp_text)
    foot_text = build(ccp_text, ccp_text + ccp_ftn)
    hdd_start = ccp_text + ccp_ftn
    hdd_end = hdd_start + ccp_hdd
    hdd_text = build(hdd_start, hdd_end)

    # 元数据：SummaryInformation / DocumentSummaryInformation
    meta = {}
    try:
        si = cfb.get_stream("\x05SummaryInformation")
        props = _ole_ps(si) if si else {}
        meta["title"] = props.get(2)
        meta["subject"] = props.get(3)
        meta["author"] = props.get(4)
        meta["keywords"] = props.get(5)
        meta["comments"] = props.get(6)
        meta["last_modified_by"] = props.get(8)
        meta["revision"] = str(props.get(9)) if props.get(9) is not None else None
        meta["created"] = props.get(12)
        meta["modified"] = props.get(13)
        meta["app_pages"] = props.get(14)
        meta["application"] = props.get(18)
        dsi = cfb.get_stream("\x05DocumentSummaryInformation")
        dprops = _ole_ps(dsi) if dsi else {}
        meta["company"] = dprops.get(15)
        meta["manager"] = dprops.get(14)
    except Exception as exc:
        warnings.append("摘要属性解析失败：%s" % exc)
    meta = {k: v for k, v in meta.items() if v}

    if not main_text:
        warnings.append("未提取到正文文本")
    warnings.append("旧版 .doc 仅提取文本、页眉页脚文本与摘要属性；字体/字号/行距/页边距等版式无法解析，版式类检查项须转存 .docx 或人工目视复核")

    doc = {
        "legacy": True,
        "paragraphs": len([ln for ln in main_text.split("\n") if ln.strip()]),
        "headers_footers_text": hdd_text,
        "footnotes_text": foot_text if ccp_ftn else "",
        "picture_chars": picture_chars,
        "has_images_guess": picture_chars > 0,
        "page_break_chars": page_break_chars,
        "ccp": {"text": ccp_text, "footnotes": ccp_ftn, "headers": ccp_hdd,
                "annotations": ccp_atn, "endnotes": ccp_edn, "textboxes": ccp_txbx},
        "format_extractable": False,
        "note": "旧版 .doc 版式不可解析；版式项标记「待人工核」",
    }

    full_parts = [main_text]
    if foot_text:
        full_parts.append("【脚注】" + foot_text)
    if hdd_text:
        full_parts.append("【页眉页脚】" + hdd_text)
    full_text = "\n".join(p for p in full_parts if p)
    return doc, meta, warnings, main_text, full_text


# ════════════════════════════════════════════════════════════════════
# PDF（标准库最小解析：对象/Info/页面/字体/ToUnicode/文本操作符）
# ════════════════════════════════════════════════════════════════════

_PDF_WS = b" \t\r\n\x00\x0c"
_PDF_DELIM = b" \t\r\n/<[]>()<>{}%"


def _pdf_unescape(b: bytes) -> bytes:
    out = bytearray()
    i = 0
    n = len(b)
    SIMPLE = {ord("n"): 10, ord("r"): 13, ord("t"): 9, ord("b"): 8,
              ord("f"): 12, ord("("): 40, ord(")"): 41, ord("\\"): 92}
    while i < n:
        c = b[i]
        if c == 0x5C and i + 1 < n:
            nx = b[i + 1]
            if nx in SIMPLE:
                out.append(SIMPLE[nx])
                i += 2
                continue
            if 48 <= nx <= 55:  # 八进制
                j = i + 1
                val = 0
                cnt = 0
                while j < n and cnt < 3 and 48 <= b[j] <= 55:
                    val = val * 8 + (b[j] - 48)
                    j += 1
                    cnt += 1
                out.append(val & 0xFF)
                i = j
                continue
            if nx in (10, 13):  # 续行
                i += 2
                if nx == 13 and i < n and b[i] == 10:
                    i += 1
                continue
            out.append(nx)
            i += 2
            continue
        out.append(c)
        i += 1
    return bytes(out)


def _pdf_bytes_to_text(b: bytes) -> str:
    if b.startswith(b"\xfe\xff"):
        return b[2:].decode("utf-16-be", "replace")
    if b.startswith(b"\xff\xfe"):
        return b[2:].decode("utf-16-le", "replace")
    try:
        return b.decode("utf-8")
    except UnicodeDecodeError:
        return b.decode("latin-1", "replace")


def _pdf_dict_string(body: bytes, key: str):
    pat = re.compile(
        rb"/" + key.encode() + rb"\s*(\((?:\\.|[^\\()])*\)|<[0-9A-Fa-f\s]+>)", re.S
    )
    m = pat.search(body)
    if not m:
        return None
    tok = m.group(1)
    if tok.startswith(b"("):
        raw = _pdf_unescape(tok[1:-1])
    else:
        hx = re.sub(rb"\s+", b"", tok[1:-1])
        if len(hx) % 2:
            hx = hx + b"0"
        try:
            raw = bytes.fromhex(hx.decode())
        except ValueError:
            return None
    s = _pdf_bytes_to_text(raw).strip("\x00 ")
    return s or None


class PdfDoc:
    def __init__(self, data: bytes):
        self.data = data
        self.objects: dict[int, bytes] = {}
        self.streams: dict[int, bytes] = {}
        self._parse()

    def _parse(self):
        pat = re.compile(rb"(\d+)\s+(\d+)\s+obj\b")
        for m in pat.finditer(self.data):
            num = int(m.group(1))
            start = m.end()
            end = self.data.find(b"endobj", start)
            if end == -1:
                end = len(self.data)
            chunk = self.data[start:end]
            si = chunk.find(b"stream")
            dict_part = chunk
            stream = None
            if si != -1:
                dict_part = chunk[:si]
                s = si + 6
                if chunk[s:s + 2] == b"\r\n":
                    s += 2
                elif chunk[s:s + 1] in (b"\n", b"\r"):
                    s += 1
                e = chunk.rfind(b"endstream")
                raw = chunk[s:e] if e != -1 else chunk[s:]
                lm = re.search(rb"/Length\s+(\d+)(?!\s+\d+\s+R)", dict_part)
                if lm:
                    ln = int(lm.group(1))
                    if 0 < ln <= len(raw):
                        raw = raw[:ln]
                stream = raw
            self.objects[num] = dict_part
            if stream is not None:
                self.streams[num] = stream

    def decoded_stream(self, num: int):
        raw = self.streams.get(num)
        if raw is None:
            return None
        d = self.objects.get(num, b"")
        if b"FlateDecode" in d:
            try:
                return zlib.decompress(raw)
            except zlib.error:
                try:
                    return zlib.decompressobj().decompress(raw)
                except Exception:
                    return None
        return raw

    def info(self) -> dict:
        meta = {}
        keys = {
            "Author": "author", "Creator": "creator", "Producer": "producer",
            "Title": "title", "Subject": "subject", "Keywords": "keywords",
            "CreationDate": "created", "ModDate": "modified",
        }
        for _num, body in self.objects.items():
            if not re.search(rb"/(Author|Producer|Creator|Title|Subject)\b", body):
                continue
            for k, out in keys.items():
                if out in meta:
                    continue
                val = _pdf_dict_string(body, k)
                if val:
                    meta[out] = val
        return meta

    def page_order(self) -> list[int]:
        root = None
        for _n, b in self.objects.items():
            if re.search(rb"/Type\s*/Catalog\b", b):
                m = re.search(rb"/Pages\s+(\d+)\s+0\s+R", b)
                if m:
                    root = int(m.group(1))
                break
        order: list[int] = []

        def walk(num, depth=0):
            if depth > 40:
                return
            b = self.objects.get(num, b"")
            if re.search(rb"/Type\s*/Pages\b", b):
                km = re.search(rb"/Kids\s*\[(.*?)\]", b, re.S)
                if km:
                    for mm in re.finditer(rb"(\d+)\s+0\s+R", km.group(1)):
                        walk(int(mm.group(1)), depth + 1)
            elif re.search(rb"/Type\s*/Page\b", b):
                order.append(num)

        if root:
            walk(root)
        if not order:
            order = sorted(n for n, b in self.objects.items()
                           if re.search(rb"/Type\s*/Page\b", b))
        return order

    def page_sizes(self, pages: list[int]) -> list[dict]:
        out = []
        seen = set()
        vals = []
        for n in pages:
            m = re.search(
                rb"/MediaBox\s*\[\s*([\d.\-]+)\s+([\d.\-]+)\s+([\d.\-]+)\s+([\d.\-]+)\s*\]",
                self.objects.get(n, b""),
            )
            if m:
                vals.append(tuple(float(x) for x in m.groups()))
        if not vals:
            for b in self.objects.values():
                m = re.search(
                    rb"/MediaBox\s*\[\s*([\d.\-]+)\s+([\d.\-]+)\s+([\d.\-]+)\s+([\d.\-]+)\s*\]", b
                )
                if m:
                    vals.append(tuple(float(x) for x in m.groups()))
        for llx, lly, urx, ury in vals:
            w = round((urx - llx) / 72.0 * 2.54, 2)
            h = round((ury - lly) / 72.0 * 2.54, 2)
            key = (w, h)
            if key in seen:
                continue
            seen.add(key)
            out.append({"width_cm": w, "height_cm": h})
        return out

    def fonts(self) -> list[dict]:
        desc_embedded = {n for n, b in self.objects.items() if re.search(rb"/FontFile[23]?\b", b)}
        res = []
        seen = set()
        for _n, b in self.objects.items():
            if not re.search(rb"/Type\s*/Font\b", b):
                continue
            m = re.search(rb"/BaseFont\s*/([^\s/\[\]<>()]+)", b)
            name = m.group(1).decode("latin-1") if m else "?"
            name = re.sub(r"^[A-Z]{6}\+", "", name)
            sub = re.search(rb"/Subtype\s*/(\w+)", b)
            subtype = sub.group(1).decode() if sub else None
            emb = False
            fdm = re.search(rb"/FontDescriptor\s+(\d+)\s+0\s+R", b)
            if fdm and int(fdm.group(1)) in desc_embedded:
                emb = True
            elif re.search(rb"/FontFile[23]?\b", b):
                emb = True
            elif b"/DescendantFonts" in b:
                dm = re.search(rb"/DescendantFonts\s*\[\s*(\d+)\s+0\s+R", b)
                db = self.objects.get(int(dm.group(1)), b"") if dm else b""
                fdm2 = re.search(rb"/FontDescriptor\s+(\d+)\s+0\s+R", db)
                if fdm2 and int(fdm2.group(1)) in desc_embedded:
                    emb = True
                elif re.search(rb"/FontFile[23]?\b", db):
                    emb = True
            key = (name, subtype)
            if key in seen:
                continue
            seen.add(key)
            res.append({"name": name, "subtype": subtype, "embedded": emb})
        return res

    def page_font_map(self, page_body: bytes) -> dict:
        cur = page_body
        for _ in range(10):
            rm = re.search(rb"/Resources\s+(\d+)\s+0\s+R", cur)
            src = self.objects.get(int(rm.group(1)), b"") if rm else cur
            fm = re.search(rb"/Font\s+(\d+)\s+0\s+R", src)
            mp = {}
            if fm:
                fdict = self.objects.get(int(fm.group(1)), b"")
                for mm in re.finditer(rb"/([^\s/\[\]<>()]+)\s+(\d+)\s+0\s+R", fdict):
                    mp[mm.group(1).decode("latin-1")] = int(mm.group(2))
            else:
                im = re.search(rb"/Font\s*<<(.*?)>>", src, re.S)
                if im:
                    for mm in re.finditer(rb"/([^\s/\[\]<>()]+)\s+(\d+)\s+0\s+R", im.group(1)):
                        mp[mm.group(1).decode("latin-1")] = int(mm.group(2))
            if mp:
                return mp
            pm = re.search(rb"/Parent\s+(\d+)\s+0\s+R", cur)
            if not pm:
                break
            cur = self.objects.get(int(pm.group(1)), b"")
        return {}

    def content_streams(self, page_body: bytes) -> list[bytes]:
        nums: list[int] = []
        m = re.search(rb"/Contents\s+(\d+)\s+0\s+R", page_body)
        if m:
            nums = [int(m.group(1))]
        else:
            m2 = re.search(rb"/Contents\s*\[(.*?)\]", page_body, re.S)
            if m2:
                nums = [int(x.group(1)) for x in re.finditer(rb"(\d+)\s+0\s+R", m2.group(1))]
        out = []
        for n in nums:
            d = self.decoded_stream(n)
            if d is not None:
                out.append(d)
        return out

    def tounicode_maps(self) -> dict:
        """font obj num -> (cmap dict, keylen)。"""
        maps = {}
        for n, b in self.objects.items():
            if not re.search(rb"/ToUnicode\s+(\d+)\s+0\s+R", b):
                continue
            m = re.search(rb"/ToUnicode\s+(\d+)\s+0\s+R", b)
            if not m:
                continue
            data = self.decoded_stream(int(m.group(1)))
            if data:
                cmap, keylen = _parse_cmap(data)
                if cmap:
                    maps[n] = (cmap, keylen)
        return maps


def _parse_cmap(data: bytes):
    cmap = {}
    keylen = 2
    for m in re.finditer(rb"beginbfchar(.*?)endbfchar", data, re.S):
        for mm in re.finditer(rb"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", m.group(1)):
            src_hex, dst_hex = mm.group(1), mm.group(2)
            try:
                src = int(src_hex, 16)
                dst = bytes.fromhex(dst_hex.decode()).decode("utf-16-be", "replace")
            except ValueError:
                continue
            if len(src_hex) <= 4:
                keylen = max(1, len(src_hex) // 2)
            cmap[src] = dst
    for m in re.finditer(rb"beginbfrange(.*?)endbfrange", data, re.S):
        seg = m.group(1)
        for mm in re.finditer(rb"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*\[(.*?)\]", seg, re.S):
            try:
                start = int(mm.group(1), 16)
            except ValueError:
                continue
            for i, v in enumerate(re.finditer(rb"<([0-9A-Fa-f]+)>", mm.group(3))):
                try:
                    cmap[start + i] = bytes.fromhex(v.group(1).decode()).decode("utf-16-be", "replace")
                except ValueError:
                    continue
        for mm in re.finditer(rb"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", seg):
            try:
                start = int(mm.group(1), 16)
                end = int(mm.group(2), 16)
                base = bytes.fromhex(mm.group(3).decode()).decode("utf-16-be", "replace")
            except ValueError:
                continue
            if end < start or end - start > 65536:
                continue
            if len(base) == 1:
                bo = ord(base)
                for c in range(start, end + 1):
                    cmap[c] = chr(bo + (c - start)) if bo + (c - start) <= 0x10FFFF else ""
            else:
                for c in range(start, end + 1):
                    cmap[c] = base
    return cmap, keylen


def _tokenize_pdf_content(data: bytes):
    toks = []
    i = 0
    n = len(data)
    while i < n:
        c = data[i]
        if c in _PDF_WS:
            i += 1
            continue
        if c == 0x25:  # % 注释
            j = data.find(b"\n", i)
            i = n if j == -1 else j + 1
            continue
        if c == 0x28:  # ( 字面量字符串（支持嵌套括号与转义）
            depth = 1
            j = i + 1
            buf = bytearray()
            while j < n:
                ch = data[j]
                if ch == 0x5C:  # 反斜杠
                    buf.append(ch)
                    if j + 1 < n:
                        buf.append(data[j + 1])
                    j += 2
                    continue
                if ch == 0x28:
                    depth += 1
                elif ch == 0x29:
                    depth -= 1
                    if depth == 0:
                        break
                buf.append(ch)
                j += 1
            toks.append(("lit", bytes(buf)))
            i = j + 1
            continue
        if c == 0x3C:  # < 或 <<
            if i + 1 < n and data[i + 1] == 0x3C:
                toks.append(("op", "<<"))
                i += 2
                continue
            j = data.find(b">", i)
            if j == -1:
                break
            toks.append(("hex", data[i + 1:j]))
            i = j + 1
            continue
        if c == 0x3E and i + 1 < n and data[i + 1] == 0x3E:
            toks.append(("op", ">>"))
            i += 2
            continue
        if c == 0x5B:
            toks.append(("op", "["))
            i += 1
            continue
        if c == 0x5D:
            toks.append(("op", "]"))
            i += 1
            continue
        if c == 0x2F:  # /Name
            j = i + 1
            while j < n and data[j] not in _PDF_DELIM:
                j += 1
            toks.append(("name", data[i + 1:j].decode("latin-1", "replace")))
            i = j
            continue
        j = i
        while j < n and data[j] not in _PDF_DELIM:
            j += 1
        word = data[i:j]
        i = j if j > i else i + 1
        if word in (b"true", b"false"):
            toks.append(("num", 1.0 if word == b"true" else 0.0))
            continue
        if word == b"null":
            toks.append(("num", 0.0))
            continue
        try:
            toks.append(("num", float(word)))
        except ValueError:
            toks.append(("op", word.decode("latin-1", "replace")))
    return toks


def _decode_show(kind: str, raw: bytes, cmap, keylen: int) -> str:
    if kind == "hex":
        hx = re.sub(rb"\s+", b"", raw)
        if len(hx) % 2:
            hx += b"0"
        try:
            b = bytes.fromhex(hx.decode())
        except ValueError:
            return ""
    else:
        b = _pdf_unescape(raw)
    if not b:
        return ""
    if cmap:
        step = 2 if keylen != 1 else 1
        if len(b) < step:
            return ""
        out = []
        for i in range(0, len(b) - step + 1, step):
            code = int.from_bytes(b[i:i + step], "big")
            out.append(cmap.get(code, ""))
        return "".join(out)
    if kind == "hex":
        if all(32 <= x <= 126 or x in (9, 10, 13) for x in b):
            return b.decode("latin-1")
        if len(b) % 2 == 0:
            try:
                return b.decode("utf-16-be")
            except UnicodeDecodeError:
                pass
        return ""
    return b.decode("latin-1", "replace")


def _extract_stream_text(stream: bytes, font_map: dict, cmap_info: dict):
    out: list[str] = []
    stack: list = []
    cur_cmap, cur_keylen = None, 2
    for kind, val in _tokenize_pdf_content(stream):
        if kind == "op":
            if val == "[":
                stack.append(["openarr", []])
            elif val == "]":
                if stack and stack[-1][0] == "openarr":
                    items = stack.pop()[1]
                    stack.append(("arr", items))
            elif val == "Tf":
                fname = None
                for k2, v2 in stack:
                    if k2 == "name":
                        fname = v2
                fnum = font_map.get(fname) if fname else None
                cur_cmap, cur_keylen = cmap_info.get(fnum, (None, 2))
                stack = []
            elif val == "Tj":
                for k2, v2 in reversed(stack):
                    if k2 in ("lit", "hex"):
                        out.append(_decode_show(k2, v2, cur_cmap, cur_keylen))
                        break
                stack = []
            elif val == "TJ":
                for k2, v2 in reversed(stack):
                    if k2 == "arr":
                        for ak, av in v2:
                            if ak in ("lit", "hex"):
                                out.append(_decode_show(ak, av, cur_cmap, cur_keylen))
                        break
                stack = []
            elif val in ("'", '"'):
                for k2, v2 in reversed(stack):
                    if k2 in ("lit", "hex"):
                        if out and not out[-1].endswith("\n"):
                            out.append("\n")
                        out.append(_decode_show(k2, v2, cur_cmap, cur_keylen))
                        break
                stack = []
            elif val in ("Td", "TD", "T*", "ET", "BT"):
                if out and not out[-1].endswith("\n"):
                    out.append("\n")
                stack = []
            else:
                stack = []
        else:
            if stack and stack[-1][0] == "openarr":
                stack[-1][1].append((kind, val))
            else:
                stack.append((kind, val))
    return "".join(out)


def _parse_pdf(data: bytes):
    warnings: list[str] = []
    pdf = PdfDoc(data)
    encrypted = b"/Encrypt" in data
    if encrypted:
        warnings.append("PDF 已加密，文本与属性提取可能失败")

    pages = pdf.page_order()
    meta = pdf.info()
    info = {
        "pages": len(pages),
        "page_sizes": pdf.page_sizes(pages),
        "fonts": pdf.fonts(),
        "encrypted": encrypted,
        "metadata": meta,
    }
    if not pages:
        warnings.append("未找到 /Type /Page 页面对象（可能使用对象流或不是有效 PDF）")

    cmap_info = pdf.tounicode_maps()
    # 全局字体名回退表（当页面资源无法解析时使用）
    global_font_map = {}
    for _n, b in pdf.objects.items():
        for mm in re.finditer(rb"/([^\s/\[\]<>()]+)\s+(\d+)\s+0\s+R", b):
            num = int(mm.group(2))
            if num in pdf.objects and re.search(rb"/Type\s*/Font\b", pdf.objects[num]):
                global_font_map.setdefault(mm.group(1).decode("latin-1"), num)

    page_texts = []
    page_chars = []
    for pn in pages:
        body = pdf.objects.get(pn, b"")
        fmap = pdf.page_font_map(body) or global_font_map
        streams = pdf.content_streams(body)
        txt = ""
        for s in streams:
            txt += _extract_stream_text(s, fmap, cmap_info)
        # 清理多余空行
        cleaned = "\n".join(line.strip() for line in txt.splitlines() if line.strip())
        page_texts.append(cleaned)
        page_chars.append(len(cleaned))

    text = "\n".join(t for t in page_texts if t)
    info["page_text_chars"] = page_chars
    if pages and sum(page_chars) == 0:
        warnings.append("未提取到文本层（可能为扫描版或使用复杂编码字体）")
    if any(not e["embedded"] for e in info["fonts"]) and text:
        warnings.append("部分字体未嵌入或未能确认嵌入状态")
    return info, meta, text, warnings


# ════════════════════════════════════════════════════════════════════
# 主入口
# ════════════════════════════════════════════════════════════════════

def extract_file(path: str) -> dict:
    """提取单个文件，返回契约 JSON 字典。"""
    with open(path, "rb") as fh:
        data = fh.read()
    name = os.path.basename(path)
    ext = os.path.splitext(name)[1].lower()
    fmt = {".docx": "docx", ".doc": "doc", ".pdf": "pdf", ".txt": "text", ".md": "text"}.get(ext, "unknown")

    result = {
        "schema": SCHEMA,
        "tool": TOOL,
        "extracted_at": _now(),
        "file": {"name": name, "ext": ext, "size": len(data), "sha256": _sha256(data)},
        "format": fmt,
        "text": "",
        "full_text": "",
        "text_chars": 0,
        "text_extractable": False,
        "metadata": {},
        "warnings": [],
    }

    if fmt == "docx":
        try:
            docx, meta, _app_pages, warns, text, full_text = _parse_docx(data)
        except Exception as exc:  # 损坏文件不崩溃
            result["warnings"].append("docx 解析异常：%s" % exc)
            return result
        result["metadata"] = meta
        result["warnings"] = warns
        result["docx"] = docx
        result["text"] = text
        result["full_text"] = full_text
        result["text_chars"] = len(text)
        result["text_extractable"] = bool(text.strip())

    elif fmt == "doc":
        try:
            doc, meta, warns, text, full_text = _parse_doc(data)
        except Exception as exc:
            result["warnings"].append("doc 解析异常：%s" % exc)
            return result
        result["metadata"] = meta
        result["warnings"] = warns
        result["doc"] = doc
        result["text"] = text
        result["full_text"] = full_text
        result["text_chars"] = len(text)
        result["text_extractable"] = bool(text.strip())

    elif fmt == "pdf":
        try:
            info, meta, text, warns = _parse_pdf(data)
        except Exception as exc:
            result["warnings"].append("pdf 解析异常：%s" % exc)
            return result
        result["metadata"] = meta
        result["warnings"] = warns
        result["pdf"] = info
        result["text"] = text
        result["full_text"] = text
        result["text_chars"] = len(text)
        result["text_extractable"] = bool(text.strip())

    elif fmt == "text":
        text = _decode_text_bytes(data)
        result["text"] = text
        result["full_text"] = text
        result["text_chars"] = len(text)
        result["text_extractable"] = bool(text.strip())
        result["encoding"] = "utf-8/gbk/utf-16 自动探测"

    else:
        result["warnings"].append("不支持的格式 %s（仅支持 .docx/.pdf/.txt/.md）" % ext)

    return result


def _decode_text_bytes(data: bytes) -> str:
    if data.startswith(b"\xff\xfe") or data.startswith(b"\xfe\xff"):
        try:
            return data.decode("utf-16")
        except UnicodeDecodeError:
            pass
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk", "big5"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", "replace")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="tender-darkbid-inspector 文档事实提取器")
    ap.add_argument("file", help="待提取文件（.docx / .pdf / .txt / .md）")
    ap.add_argument("-o", "--output", help="写入 JSON 结果文件（默认打印到 stdout）")
    ap.add_argument("--text", help="额外写入纯文本文件路径")
    ap.add_argument("--compact", action="store_true", help="输出紧凑 JSON")
    args = ap.parse_args(argv)

    if not os.path.isfile(args.file):
        print("错误：文件不存在：%s" % args.file, file=sys.stderr)
        return 2

    res = extract_file(args.file)
    payload = json.dumps(res, ensure_ascii=False, indent=None if args.compact else 1)
    if args.output:
        with open(args.output, "w", encoding="utf-8") as fh:
            fh.write(payload)
        print("已写入 %s（%s，%d 字，%s）" % (
            args.output, res["format"], res["text_chars"],
            "可提取文本" if res["text_extractable"] else "无文本层"), file=sys.stderr)
    else:
        print(payload)
    if args.text:
        with open(args.text, "w", encoding="utf-8") as fh:
            fh.write(res.get("full_text") or res.get("text") or "")
        print("已写入纯文本 %s" % args.text, file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
