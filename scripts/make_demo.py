#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tender-darkbid-inspector · 生成全脱敏演示样例（docx / txt）

生成文件位于 assets/demo/ ：
  - 招标文件-脱敏样例.docx
  - 暗标投标文件-合规样例.docx
  - 暗标投标文件-违规样例.docx
  - 暗标投标文件-违规样例.txt

全部为虚构内容，不含任何真实招标文件与真实投标人信息。
用法：python scripts/make_demo.py
"""
from __future__ import annotations

import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
DEMO = ROOT / "assets" / "demo"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
DOC_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'


def esc(s: str) -> str:
    return escape(str(s))


def _rpr(font: str, size_pt: float, vanish: bool = False) -> str:
    v = "<w:vanish/>" if vanish else ""
    return (
        '<w:rPr><w:rFonts w:ascii="%s" w:eastAsia="%s" w:hAnsi="%s"/>'
        '<w:sz w:val="%d"/>%s</w:rPr>' % (font, font, font, int(round(size_pt * 2)), v)
    )


def _run(text: str, font: str, size_pt: float, vanish: bool = False, raw: str = "") -> str:
    """raw='del' 时用 w:delText。"""
    tag = "w:delText" if raw == "del" else "w:t"
    return '<w:r>%s<%s xml:space="preserve">%s</%s></w:r>' % (
        _rpr(font, size_pt, vanish), tag, esc(text), tag)


def para(text: str, font: str = "宋体", size_pt: float = 12.0, line: float = 1.5,
         align: str = "both", style: str | None = None,
         before: str = "", after: str = "", hidden: bool = False) -> str:
    ppr = ["<w:pPr>"]
    if style:
        ppr.append('<w:pStyle w:val="%s"/>' % style)
    if line:
        ppr.append('<w:spacing w:line="%d" w:lineRule="auto"/>' % int(round(line * 240)))
    if align:
        ppr.append('<w:jc w:val="%s"/>' % align)
    ppr.append("</w:pPr>")
    runs = "".join(r if isinstance(r, str) else r for r in [before, _run(text, font, size_pt, hidden), after])
    return "<w:p>%s%s</w:p>" % ("".join(ppr), runs)


def doc_xml(body: str, margins_cm: float = 2.5, has_header: bool = False,
            has_footer: bool = False) -> str:
    m = int(round(margins_cm * 567))
    sect = ["<w:sectPr>"]
    if has_header:
        sect.append('<w:headerReference w:type="default" r:id="rId2"/>')
    if has_footer:
        sect.append('<w:footerReference w:type="default" r:id="rId3"/>')
    sect.append('<w:pgSz w:w="11906" w:h="16838"/>')
    sect.append('<w:pgMar w:top="%d" w:right="%d" w:bottom="%d" w:left="%d" '
                'w:header="851" w:footer="992" w:gutter="0"/>' % (m, m, m, m))
    sect.append("</w:sectPr>")
    return (
        DECL + '<w:document xmlns:w="%s" xmlns:r="%s"><w:body>%s%s</w:body></w:document>'
        % (W_NS, R_NS, body, "".join(sect)))


def styles_xml(default_font: str = "宋体", default_size: float = 12.0) -> str:
    return (
        DECL + '<w:styles xmlns:w="' + W_NS + '">'
        + "<w:docDefaults><w:rPrDefault><w:rPr>"
        + '<w:rFonts w:ascii="%s" w:eastAsia="%s" w:hAnsi="%s"/><w:sz w:val="%d"/>'
        % (default_font, default_font, default_font, int(default_size * 2))
        + "</w:rPr></w:rPrDefault></w:docDefaults>"
        + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="正文"/></w:style>'
        + '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>'
          '<w:basedOn w:val="Normal"/><w:rPr><w:rFonts w:eastAsia="黑体" w:ascii="黑体"/>'
          '<w:sz w:val="30"/></w:rPr></w:style>'
        + "</w:styles>"
    )


CT_HEAD = (
    DECL + '<Types xmlns="%s">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' % CT_NS
)
CT_FOOT = "</Types>"
CT_HEADER = '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
CT_FOOTER = '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
CT_COMMENTS = '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'

ROOT_RELS = (
    DECL + '<Relationships xmlns="%s">'
    '<Relationship Id="rId1" Type="%s/officeDocument" Target="word/document.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
    '<Relationship Id="rId3" Type="%s/extended-properties" Target="docProps/app.xml"/>'
    "</Relationships>" % (PKG_REL, DOC_REL, DOC_REL)
)


def doc_rels(has_header=False, has_footer=False, has_comment=False, hyperlink: str | None = None) -> str:
    rels = ['<Relationship Id="rId1" Type="%s/styles" Target="styles.xml"/>' % DOC_REL]
    if has_header:
        rels.append('<Relationship Id="rId2" Type="%s/header" Target="header1.xml"/>' % DOC_REL)
    if has_footer:
        rels.append('<Relationship Id="rId3" Type="%s/footer" Target="footer1.xml"/>' % DOC_REL)
    if has_comment:
        rels.append('<Relationship Id="rId4" Type="%s/comments" Target="comments.xml"/>' % DOC_REL)
    if hyperlink:
        rels.append('<Relationship Id="rId10" Type="%s/hyperlink" Target="%s" TargetMode="External"/>'
                    % (DOC_REL, esc(hyperlink)))
    return DECL + '<Relationships xmlns="%s">%s</Relationships>' % (PKG_REL, "".join(rels))


def core_xml(author="", last_modified_by="", title="", created="2026-12-20T08:00:00Z",
             modified="2026-12-21T09:00:00Z", revision="1") -> str:
    def opt(tag, val):
        return "<%s>%s</%s>" % (tag, esc(val), tag) if val else ""
    return (
        DECL + '<cp:coreProperties '
        'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        + opt("dc:creator", author) + opt("cp:lastModifiedBy", last_modified_by)
        + opt("dc:title", title)
        + '<dcterms:created xsi:type="dcterms:W3CDTF">%s</dcterms:created>' % created
        + '<dcterms:modified xsi:type="dcterms:W3CDTF">%s</dcterms:modified>' % modified
        + "<cp:revision>%s</cp:revision>" % esc(revision)
        + "</cp:coreProperties>"
    )


def app_xml(company="", pages="1", application="Microsoft Office Word") -> str:
    comp = "<Company>%s</Company>" % esc(company) if company else ""
    return (
        DECL + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
        'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        "<Application>%s</Application><Pages>%s</Pages>%s</Properties>" % (esc(application), pages, comp)
    )


def make_docx(path: Path, body: str, *, default_font="宋体", default_size=12.0,
              margins_cm=2.5, header_xml: str | None = None, footer_xml: str | None = None,
              comments_xml: str | None = None, hyperlink: str | None = None,
              core: dict | None = None, app: dict | None = None):
    ct = [CT_HEAD]
    if header_xml:
        ct.append(CT_HEADER)
    if footer_xml:
        ct.append(CT_FOOTER)
    if comments_xml:
        ct.append(CT_COMMENTS)
    ct.append(CT_FOOT)
    parts = {
        "[Content_Types].xml": "".join(ct),
        "_rels/.rels": ROOT_RELS,
        "word/document.xml": doc_xml(body, margins_cm=margins_cm,
                                     has_header=bool(header_xml), has_footer=bool(footer_xml)),
        "word/styles.xml": styles_xml(default_font, default_size),
        "word/_rels/document.xml.rels": doc_rels(bool(header_xml), bool(footer_xml),
                                                  bool(comments_xml), hyperlink),
        "docProps/core.xml": core_xml(**(core or {})),
        "docProps/app.xml": app_xml(**(app or {})),
    }
    if header_xml:
        parts["word/header1.xml"] = header_xml
    if footer_xml:
        parts["word/footer1.xml"] = footer_xml
    if comments_xml:
        parts["word/comments.xml"] = comments_xml
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, content in parts.items():
            zf.writestr(name, content)


def header_part(text: str, font="宋体", size_pt=9.0) -> str:
    return (DECL + '<w:hdr xmlns:w="%s"><w:p>%s</w:p></w:hdr>'
            % (W_NS, _run(text, font, size_pt)))


def footer_page_field(font="宋体", size_pt=10.5) -> str:
    rpr = _rpr(font, size_pt)
    return (
        DECL + '<w:ftr xmlns:w="%s"><w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
        '<w:r>%s<w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r>%s<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        '<w:r>%s<w:fldChar w:fldCharType="end"/></w:r>'
        "</w:p></w:ftr>" % (W_NS, rpr, rpr, rpr)
    )


# ────────────────────────────────────────────────────────────────────
# 招标文件（脱敏样例）
# ────────────────────────────────────────────────────────────────────

def build_tender():
    ps = []
    ps.append(para("××市政府采购项目招标文件（脱敏样例）", font="黑体", size_pt=18, align="center"))
    ps.append(para("项目名称：××市智慧园区运维服务采购项目（虚构）", align="left"))
    ps.append(para("项目编号：XXCG-2026-0001（虚构）", align="left"))
    ps.append(para("第一章 招标公告", font="黑体", size_pt=15, style="Heading1", align="left"))
    ps.append(para("本项目采用公开招标方式，欢迎符合条件的供应商参加投标。"))
    ps.append(para("第二章 投标人须知", font="黑体", size_pt=15, style="Heading1", align="left"))
    ps.append(para("投标文件分为商务文件、技术文件（暗标）两部分，分别编制。"))
    ps.append(para("3.2 暗标制作要求", font="黑体", size_pt=14, style="Heading1", align="left"))
    ps.append(para("（1）暗标文件正文统一使用宋体小四（12pt），行距为 1.5 倍。"))
    ps.append(para("（2）暗标文件采用 A4 纸，页边距上下左右均为 2.5 厘米。"))
    ps.append(para("（3）暗标文件不得设置页眉；页脚仅居中显示页码。"))
    ps.append(para("（4）暗标文件不得出现投标人名称、地址、联系人、电话、商标、统一社会信用代码、资质证书编号等可识别投标人身份的信息。"))
    ps.append(para("（5）暗标文件由技术方案、项目实施计划、售后服务方案三部分组成，不得混入商务、资格及报价材料。"))
    ps.append(para("（6）暗标文件总页数不超过 100 页。"))
    body = "".join(ps)
    make_docx(
        DEMO / "招标文件-脱敏样例.docx", body,
        core={"title": "招标文件（脱敏样例）", "author": "", "last_modified_by": ""},
        app={"company": "", "pages": "2"},
    )


# ────────────────────────────────────────────────────────────────────
# 暗标投标文件 · 合规样例
# ────────────────────────────────────────────────────────────────────

def build_bid_ok():
    ps = []
    ps.append(para("××市智慧园区运维服务采购项目", font="黑体", size_pt=16, align="center"))
    ps.append(para("暗标文件", font="黑体", size_pt=14, align="center"))
    ps.append(para("第一章 技术方案", font="黑体", size_pt=15, style="Heading1", align="left"))
    ps.append(para("本项目技术方案围绕智慧园区运维服务展开，涵盖设备巡检、故障响应、平台运维与安全保障等内容。"))
    ps.append(para("运维团队按照标准化流程开展日常巡检，建立问题台账，确保系统稳定运行。"))
    ps.append(para("第二章 项目实施计划", font="黑体", size_pt=15, style="Heading1", align="left"))
    ps.append(para("项目在合同签订后立即启动，分为准备阶段、实施阶段与验收阶段，各阶段设置里程碑节点。"))
    ps.append(para("实施过程中定期汇报进展，及时协调解决实施中遇到的问题。"))
    ps.append(para("第三章 售后服务方案", font="黑体", size_pt=15, style="Heading1", align="left"))
    ps.append(para("提供 7×24 小时服务响应，一般问题 2 小时内响应，重大问题 1 小时内到达现场。"))
    ps.append(para("定期开展客户回访与服务满意度调查，持续改进服务质量。"))
    body = "".join(ps)
    make_docx(
        DEMO / "暗标投标文件-合规样例.docx", body,
        default_font="宋体", default_size=12.0, margins_cm=2.5,
        footer_xml=footer_page_field(),
        core={"title": "", "author": "", "last_modified_by": "", "revision": "1"},
        app={"company": "", "pages": "3"},
    )


# ────────────────────────────────────────────────────────────────────
# 暗标投标文件 · 违规样例（用于回归测试）
# ────────────────────────────────────────────────────────────────────

def build_bid_bad():
    BAD_FONT = "微软雅黑"
    BAD_SIZE = 10.5
    ps = []
    ps.append(para("××市智慧园区运维服务采购项目暗标文件", font=BAD_FONT, size_pt=BAD_SIZE,
                   line=1.0, align="center"))
    # 正文出现单位名称 + 统一社会信用代码（B 层）
    ps.append(para("我公司（××建设集团有限公司，统一社会信用代码 91110000MA01ABCD2X）"
                   "长期从事智慧园区运维服务，具有丰富经验。", font=BAD_FONT, size_pt=BAD_SIZE, line=1.0))
    ps.append(para("第一章 技术方案", font=BAD_FONT, size_pt=BAD_SIZE, line=1.0, align="left"))
    ps.append(para("本项目技术方案涵盖设备巡检、故障响应、平台运维与安全保障等内容。",
                   font=BAD_FONT, size_pt=BAD_SIZE, line=1.0))
    # 隐藏文字（C 层）：含联系人与电话
    ps.append(para("项目联系人：张某某 13800000000", font=BAD_FONT, size_pt=BAD_SIZE, line=1.0,
                   hidden=True))
    # 修订：插入与删除（C 层）
    ps.append(
        '<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr>'
        '<w:r>%s<w:t>运维方案</w:t></w:r>'
        '<w:ins w:id="2" w:author="王五" w:date="2026-12-21T09:00:00Z">%s</w:ins>'
        '<w:del w:id="3" w:author="王五" w:date="2026-12-21T09:10:00Z">%s</w:del>'
        "</w:p>"
        % (_rpr(BAD_FONT, BAD_SIZE), _run("包含驻场服务", BAD_FONT, BAD_SIZE),
           _run("原方案已废止", BAD_FONT, BAD_SIZE, raw="del"))
    )
    # 批注引用（C 层）
    ps.append(
        '<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr>'
        '<w:commentRangeStart w:id="1"/><w:r>%s<w:t>我方在本地设有服务网点，联系邮箱见附件。</w:t></w:r>'
        '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>'
        % _rpr(BAD_FONT, BAD_SIZE)
    )
    # 超链接（C 层）
    ps.append(
        '<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr>'
        '<w:hyperlink r:id="rId10"><w:r>%s<w:t>公司官网联系方式</w:t></w:r></w:hyperlink></w:p>'
        % _rpr(BAD_FONT, BAD_SIZE)
    )
    ps.append(para("第二章 项目实施计划", font=BAD_FONT, size_pt=BAD_SIZE, line=1.0, align="left"))
    ps.append(para("项目按准备、实施、验收三阶段推进。", font=BAD_FONT, size_pt=BAD_SIZE, line=1.0))
    # 混入商务材料（D 层）
    ps.append(para("附：投标函、开标一览表、分项报价表（商务材料误混入暗标）",
                   font=BAD_FONT, size_pt=BAD_SIZE, line=1.0))

    body = "".join(ps)
    comments = (
        DECL + '<w:comments xmlns:w="%s">'
        '<w:comment w:id="1" w:author="李工" w:date="2026-12-21T10:00:00Z">'
        "<w:p><w:r><w:t>此处请补充公司地址信息，便于评委联系</w:t></w:r></w:p>"
        "</w:comment></w:comments>" % W_NS
    )
    make_docx(
        DEMO / "暗标投标文件-违规样例.docx", body,
        default_font=BAD_FONT, default_size=BAD_SIZE, margins_cm=2.0,
        header_xml=header_part("××建设集团有限公司"),
        footer_xml=footer_page_field(),
        comments_xml=comments,
        hyperlink="mailto:bid@example.com",
        core={"title": "暗标投标文件", "author": "VendorAdmin", "last_modified_by": "李工", "revision": "7"},
        app={"company": "××建设集团有限公司", "pages": "8"},
    )


def build_txt():
    lines = [
        "××市智慧园区运维服务采购项目 暗标文件（违规样例·纯文本）",
        "",
        "第一章 技术方案",
        "我公司（××建设集团有限公司，统一社会信用代码 91110000MA01ABCD2X）技术方案如下。",
        "联系人：张某某，电话：13800000000。",
        "第二章 项目实施计划",
        "项目按准备、实施、验收三阶段推进。",
    ]
    (DEMO / "暗标投标文件-违规样例.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")


def main():
    DEMO.mkdir(parents=True, exist_ok=True)
    build_tender()
    build_bid_ok()
    build_bid_bad()
    build_txt()
    for f in sorted(DEMO.iterdir()):
        print("%-36s %7d bytes" % (f.name, f.stat().st_size))


if __name__ == "__main__":
    main()
