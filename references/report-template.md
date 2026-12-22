# 报告契约与模板（report-template）

`check.json` 的结构定义与 `render_report.py` 的渲染输入一致。智能体完成核对后按本 schema 写出 `check.json`，再渲染为 Markdown 报告。

## 一、check.json schema

```json
{
  "schema": "tender-darkbid-inspector/report@1",
  "project": "项目名称（可留空）",
  "generated_at": "2026-12-22T15:30:00+08:00",
  "files": {
    "tender": {"name": "招标文件.docx", "text_extractable": true},
    "bid": {"name": "暗标投标文件.docx", "text_extractable": true}
  },
  "requirements": [
    {
      "id": "R1",
      "source": "第三章 3.2 第(1)项",
      "quote": "暗标文件正文统一使用宋体小四",
      "criterion": "正文中文字体=宋体，字号=12pt",
      "status": "fail",
      "evidence": "第 5 段「本项目实施方案…」为微软雅黑 12pt；全文 12 段中 3 段字号 10.5pt",
      "finding": "正文字体与字号不符合要求",
      "fix": "全文正文改为宋体小四，重新检查"
    }
  ],
  "redlines": [
    {
      "id": "B1",
      "layer": "B",
      "source": "暗标通用红线",
      "quote": "不得出现可识别投标人身份的信息",
      "status": "fail",
      "evidence": "第 2 段正文出现「××建设集团有限公司」（统一社会信用代码 91110000XXXXXXXXXX）",
      "finding": "正文出现投标人单位名称及信用代码",
      "fix": "删除/脱敏单位名称、代码及相关表述"
    }
  ],
  "manual_checks": [
    {
      "id": "M1",
      "item": "页眉是否为空",
      "reason": "扫描版 PDF，无文本层",
      "suggestion": "请目视核对每页页眉是否为空"
    }
  ],
  "notes": ["可选补充说明"]
}
```

### 字段约束
- `requirements[].id`：`R1…Rn`，与招标文件要求一一对应；`manual` 与 `na` 也列在此表（状态区分）。
- `redlines[].id`：`A*` 不在此表；`B1…` 正文身份，`C1…` 元数据，`D1…` 结构齐套。
- `status` 只能是 `pass` / `fail` / `manual` / `na`。
- `evidence` 必填具体实测值或位置（段落序号 / 页序号 / 摘录），不得写「已检查」。
- `manual_checks`：汇总所有需要人工确认的项（可与 requirements/redlines 中 `manual` 重复，用于首屏提示）。
- 招标文件要求 R 表的 `quote` 必须来自招标文件原文逐字引用。

## 二、Markdown 报告模板（render_report.py 输出结构）

```markdown
# 清标检查报告

| 项 | 内容 |
|---|---|
| 项目 | {project} |
| 招标文件 | {files.tender.name} |
| 暗标投标文件 | {files.bid.name} |
| 检查时间 | {generated_at} |
| 工具 | tender-darkbid-inspector v0.1 |

## 结论

**不通过 {fail} 项 · 待人工核 {manual} 项 · 通过 {pass} 项 · 不适用 {na} 项**

{首屏提示：如有 fail 先列高风险；如无 fail 且无 manual，明确写「未发现不通过项」但不写「保证合规」}

## 一、不通过清单（先处理）

| 编号 | 层 | 要求 / 依据 | 问题 | 实测证据 | 建议改法 |
|---|---|---|---|---|---|
...

## 二、待人工核清单

| 编号 | 检查项 | 原因 | 建议 |
|---|---|---|---|
...

## 三、逐项检查表（招标文件格式要求）

| 编号 | 条款出处 | 要求原文 | 判定 | 实测 / 证据 | 问题与建议 |
|---|---|---|---|---|---|
...

## 四、通用红线检查（B 正文身份 / C 元数据 / D 结构齐套）

| 编号 | 层 | 依据 | 判定 | 实测 / 证据 | 问题与建议 |
|---|---|---|---|---|---|

## 五、统计

- 通过 pass：X
- 不通过 fail：Y
- 待人工核 manual：Z（**待人工核不等于通过**）
- 不适用 na：W

## 六、说明

- 本报告为投标文件递交前格式辅助自查，不构成法律意见，不替代评标委员会判定。
- 判定口径以招标文件原文为准；无法确认项已标注「待人工核」，请人工复核后再递交。
```

## 三、渲染命令

```bash
python scripts/render_report.py check.json -o "清标检查报告.md"
```

- 输入：`check.json`
- 输出：Markdown 报告文件；同时打印四态计数到 stdout
- 无 `-o` 时输出到 stdout（仅报告），计数打印到 stderr
