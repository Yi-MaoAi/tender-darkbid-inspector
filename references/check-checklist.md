# 检查口径清单（check-checklist）

本文件定义四层检查的判据与提取字段对应关系。**招标文件原文优先**；本文件只提供通用红线与字段说明。

## 一、A 层：格式版式（要求来源 = 招标文件原文）

从招标文件抽取的每条要求 R，按下表找实测字段。招标文件写了几条就查几条。

| 招标文件常见要求 | 实测字段（extract-bid.json） | 判定要点 |
|---|---|---|
| 字体（宋体/仿宋/黑体等） | `docx.stats.fonts`、`docx.paragraphs[].font`、`docx.style_defaults.font` | 全部正文段落字体一致且等于要求；字体名比对去空格、含中英文别名（SimSun=宋体，SimHei=黑体，FangSong=仿宋，KaiTi=楷体，Microsoft YaHei=微软雅黑） |
| 字号（小四=12pt、四号=14pt、三号=16pt 等） | `docx.stats.sizes_pt`、`docx.paragraphs[].size_pt` | 换算：初号42 / 小初36 / 一号26 / 小一24 / 二号22 / 小二18 / 三号16 / 小三15 / 四号14 / 小四12 / 五号10.5 / 小五9（单位 pt）。任一正文字号不符即 fail，给段落序号 |
| 行距（1.5 倍/固定值 28 磅/单倍） | `docx.paragraphs[].line_spacing`、`docx.stats.line_spacing` | 固定值看 `line_rule=exact` + `line_value` pt；倍数看 `line_rule=auto` + `line_value/240` |
| 页边距（上下左右 2.5cm 等） | `docx.page_setup.margins_cm` | 直接比对 cm；容差 0.05cm |
| 纸张（A4 等） | `docx.page_setup.{paper,width_cm,height_cm}`；`pdf.page_sizes` | A4=21.0×29.7cm |
| 页眉（不得设置/须空白） | `docx.headers[]`；PDF 用页顶文本区域 | 有实质文字即 fail；仅域名/页码除外（依招标文件） |
| 页脚/页码（居中页码、不得其他内容） | `docx.footers[]`、`docx.has_page_number_field` | 页码域 `PAGE` 是否存在；页脚其余文字是否为空 |
| 对齐/首行缩进 | `docx.paragraphs[].align`、`docx.stats.align` | left/center/right/both |
| 页数上限 | `pdf.pages`；docx 用 `docx.page_count_estimates` 或 `manual` | 分页估算不可靠时判 `manual`，写明实测值与「需在 Word 中确认页数」 |
| 暗标标识写法（封面/页眉标注"暗标"等） | `docx.text` 检索 | 按原文要求核 |
| 篇目组成（技术方案/实施计划/售后等） | `docx.headings[]`、目录段落 | 见 D 层 |

> 招标文件未给出的格式项 → 不检查该项（不设默认值）。
> 扫描版 PDF（`text_extractable=false`）→ 版式类全部 `manual`。

## 二、B 层：正文身份泄露（通用红线，始终执行）

在投标文件 `text`（含页眉页脚、批注、隐藏文字）中扫描，命中即记录：命中文本 + 段落序号 + 段落上下文摘录。

正则参考（大小写不敏感）：

| 类型 | 模式（示例） | 说明 |
|---|---|---|
| 单位名称 | `[\u4e00-\u9fa5A-Za-z0-9（）()·]{2,30}(有限公司|有限责任公司|股份有限公司|集团|研究院|设计院|研究院有限公司|事务所|合伙|厂|中心)` | 命中后剔除招标文件原文中出现的采购人/代理机构名 |
| 统一社会信用代码 | `[0-9A-HJ-NPQRTUWXY]{2}\d{6}[0-9A-HJ-NPQRTUWXY]{10}` | 18 位 |
| 电话/手机 | `(1[3-9]\d{9})`、`0\d{2,3}[-— ]?\d{7,8}`、`\d{3,4}-\d{7,8}` | 招标文件允许的采购人电话除外 |
| 邮箱/网址 | `[\w.+-]+@[\w-]+\.[\w.]+`、`https?://`、`www\.` | |
| 商标/注册标 | `®|™|©` | 正文出现商标符号 |
| 法定代表人/人员 | 结合 `人员姓名` 模式：`(法定代表人|授权代表|项目经理|技术负责人|联系人)[:：\s]*[\u4e00-\u9fa5]{2,4}` | 招标文件要求暗标匿名即 fail |
| 证书/资质编号 | `(证书编号|资质证书|编号)[:：\s]*[A-Za-z0-9\-]{4,}` | |
| 地址 | `(地址|住所|注册地)[:：\s]*[\u4e00-\u9fa5A-Za-z0-9#\-号栋层室]{4,}` | |

注意：
- 命中词若与**招标文件原文中的采购人、代理机构、评审地点名称**相同，不算投标人泄露，落 `na` 并注明来源。
- 行业通用词（「中心」「集团」单独出现）不单独判定，需带地域/字号前缀。
- 仅「检测到疑似」而无法确证为投标人自身的 → `manual`，给出摘录请人工判断。

## 三、C 层：文件元数据（通用红线，始终执行）

| 项 | 字段 | 违规判定 |
|---|---|---|
| Word 作者 | `metadata.author` | 非空且非「Administrator/Windows 用户/未知」等通用名 → 泄漏风险；含单位名/人名即 fail |
| 最后修改者 | `metadata.last_modified_by` | 同上 |
| 公司 | `metadata.company`（app.xml） | 非空即 fail（单位信息） |
| 修订记录 | `docx.revisions` | `insertions>0 或 deletions>0 或 format_changes>0` → fail（可还原修改者身份/历史） |
| 批注 | `docx.comments[]` | 存在即 fail（作者名泄露） |
| 隐藏文字 | `docx.hidden_text[]` | 存在即 fail（隐藏信息可被还原） |
| PDF 属性 | `pdf.metadata.{author,creator,producer,title}` | 含单位/人名/软件账号 → fail；Produce 常见默认值不算泄露（如 Microsoft Word、LibreOffice），但作者/标题/创建者非空需核 |
| 图片 EXIF | `docx.images[].exif`、PDF 内图片（v0.1 不提取 PDF 图片 EXIF，标 manual） | 出现相机型号/作者/软件/版权所有 → 提示人工核或 fail（依内容） |
| 内嵌对象名 | `docx.embedded_objects[].name` | 文件名含单位名/项目名 → fail |
| 超链接 | `docx.links[].url` | mailto 或指向企业官网/网盘 → fail |

「发现即可疑」的判定原则：字段值非空且不属于软件默认/系统通用值，且无法在招标文件中找到允许依据 → 至少 `manual`；明显为投标人信息 → `fail`。

## 四、D 层：结构齐套（依据招标文件）

| 检查 | 依据字段 | 判定 |
|---|---|---|
| 必需篇目齐全 | `docx.headings[]`、正文目录段落 | 对照招标文件要求的篇目清单，缺篇 → fail |
| 误混商务/资格/报价材料 | `text` 检索「投标函、开标一览表、报价表、分项报价、营业执照、资质证书副本、法定代表人身份证明、授权委托书、业绩表、财务报表、社保」 | 暗标中不应出现 → fail |
| 空白页/异常附件 | `docx.paragraphs` 空段、`pdf.pages` 与文本量 | 仅提示 |

## 五、判定四态

- `pass`：有可复查的实测值满足要求（evidence 须给值，如「全部 12 段正文 = 宋体 12pt」）
- `fail`：有可复查的实测值违反要求（evidence 给具体段落/页码 + 实测值）
- `manual`：无法确认（扫描件、需目视、字段提取失败、要求表述模糊）
- `na`：招标文件未提该要求，且通用红线不涉及

聚合规则：报告首屏「不通过 N / 待人工核 M / 通过 K / 不适用 J」，四态分别计数，**不得将 manual 并入 pass**。

## 六、位置定位规则

- DOCX：用段落序号（从 1 起）与所在小节标题；无稳定页码时不虚构页码。
- PDF：给页序号（从 1 起）+ 页内页顶/页中/页底；无文本层时给页序号并注明「需目视」。
- 检索命中：给段落序号 + 前后 15 字上下文摘录。
