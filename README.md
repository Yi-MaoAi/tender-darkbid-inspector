# tender-darkbid-inspector · 项目招标（暗标）清标格式检查

> Tender Dark-Bid Format Inspector — 上传招标文件 + 暗标投标文件 → 按招标文件暗标格式要求逐项检查 → 输出检查报告

一个面向项目招标暗标投标人的 Skill：源码公开，非商用免费，**商用需书面授权**。

- 中文名：项目招标（暗标）清标格式检查
- 英文名：**Tender Dark-Bid Format Inspector**（Skill / 仓库 ID：`tender-darkbid-inspector`）

## 快速使用

1. 在支持从 GitHub 加载 Skill 的智能体平台中安装本仓库
2. 上传两份文件：招标文件、已完成的暗标投标文件（`.docx` / `.doc` / `.pdf` / `.txt` / `.md`）
3. 说「检查暗标」或「清标」，获取检查报告

无需安装环境、无需配置参数、无需懂各地规则。要求全部来自上传的招标文件。

## 检查范围

| 层 | 内容 | 依据 |
|---|---|---|
| A 格式版式 | 字体、字号、行距、页边距、页眉页脚、页码、页数上限、封面目录等 | 招标文件暗标制作要求逐条原文，写几条查几条 |
| B 正文身份泄露 | 单位名称、信用代码、法人/代理人、地址电话、商标、证书与业绩名称 | 暗标通用红线 + 招标文件明列禁用信息 |
| C 文件元数据 | Word 作者/修订/批注/隐藏文字、PDF 属性、图片 EXIF、内嵌对象名 | 暗标「不得出现可识别身份信息」要求 |
| D 结构齐套 | 暗标篇目齐全性、是否混入商务/资格/报价材料 | 招标文件暗标文件组成要求 |

**判定四态**：`通过` / `不通过` / `待人工核` / `不适用`。`待人工核 ≠ 通过`。
**硬纪律**：不臆造要求（带条款出处）、不假判、不猜定位、本地处理不联网、不代改文件。

## 仓库结构

```text
tender-darkbid-inspector/
├── SKILL.md                      # 智能体入口：触发词、工作流、四态判定、硬纪律
├── references/
│   ├── check-checklist.md        # A/B/C/D 四层检查口径与字段对应
│   └── report-template.md        # check.json schema 与报告模板
├── scripts/
│   ├── extract.py                # 文档事实提取器（.docx/.doc/.pdf/.txt/.md → JSON）
│   ├── render_report.py          # check.json → Markdown 报告
│   ├── render_html.py            # check.json → 网页版报告（风格B 仪表盘，单文件离线）
│   └── make_demo.py              # 重新生成全脱敏演示样例
├── assets/demo/                  # 脱敏样例：招标文件 + 合规/违规暗标
├── examples/                     # sample-check.json 与 sample-report.md / .html
├── tests/                        # 提取器 / 报告渲染回归测试
├── .github/workflows/ci.yml      # CI：生成样例 + 跑全部测试
└── LICENSE / NOTICE / DISCLAIMER.md / CONTRIBUTING.md / SECURITY.md
```

依赖：**Python 3.11+ 标准库，无第三方包**；仅读取本地文件，不联网。

## 本地运行

```bash
# 1. 生成全脱敏演示样例（可选，仓库已带）
python scripts/make_demo.py

# 2. 提取两份文件的事实
python scripts/extract.py "assets/demo/招标文件-脱敏样例.docx" -o extract-tender.json
python scripts/extract.py "assets/demo/暗标投标文件-违规样例.docx" -o extract-bid.json

# 3. 由智能体按 check-checklist 判定并写 check.json，然后渲染报告
python scripts/render_report.py examples/sample-check.json -o 清标检查报告.md
python scripts/render_html.py  examples/sample-check.json -o 清标检查报告.html

# 4. 运行测试
python -m unittest discover -s tests -v
```

样例报告见 [`examples/sample-report.md`](./examples/sample-report.md)（网页版：[`examples/sample-report.html`](./examples/sample-report.html)）。
HTML 报告为单文件、零外部资源、支持深色模式与打印（Ctrl+P 存 PDF）。

> 旧版 `.doc` 仅提取正文与摘要属性，版式项（字体/字号/行距/页边距/编号）不可解析，
> 会自动归入「待人工核」，需另存为 `.docx` 后重跑或人工目视。

## 著作权与授权

```text
Copyright (c) 2026 KouZiQiang. All rights reserved.
```

| 行为 | 授权条件 |
|---|---|
| 个人学习、研究、教学、非营利与公开开源项目 | **免费**，保留版权与许可声明、修改需标注 |
| 集成进付费软件/SaaS/商业智能体平台、收费代检或咨询服务、企业对外投标经营使用、收费培训或再分发为商业功能 | **须事先取得书面授权**：lyxiaokou@126.com |

完整条款见 [`LICENSE`](./LICENSE)，署名声明见 [`NOTICE`](./NOTICE)，
免责声明见 [`DISCLAIMER.md`](./DISCLAIMER.md)，贡献许可见 [`CONTRIBUTING.md`](./CONTRIBUTING.md)，
安全与隐私见 [`SECURITY.md`](./SECURITY.md)。

> **许可提示**：本仓库采用 Source-Available 双轨许可（源码公开，非 OSI 开源许可）。
> 若希望完全 OSI 开源、允许自由商用，可将 `LICENSE` 替换为 MIT 全文并同步更新本节。

## 发布到 GitHub

**发布前检查（已完成）**：
- `LICENSE`、`NOTICE`、`README.md`、`SECURITY.md` 已填入署名 `KouZiQiang` 与邮箱 `lyxiaokou@126.com`
- `assets/demo/` 全部样例由 `make_demo.py` 程序生成，已脱敏，无真实招标文件与投标人信息
- 单元测试与回归通过（`python -m unittest discover -s tests`）

**推送命令**（将 `<your-username>` 替换为你的 GitHub 用户名）：

```bash
cd tender-darkbid-inspector
git remote add origin https://github.com/<your-username>/tender-darkbid-inspector.git
git push -u origin main
git push origin v0.1.0
```

在 GitHub 新建仓库时建议：
- 描述：`项目招标（暗标）清标格式检查 Skill｜Tender Dark-Bid Format Inspector｜按招标要求逐项检查并输出报告`
- Topics：`tender`、`dark-bid`、`bid-format-check`、`skill`、`compliance`、`docx`、`pdf`
- 不勾选「Add a license file」（仓库已有自定义 `LICENSE`）
- 发布 Release `v0.1` 并在说明中重复商用授权提示

## 免责声明

本工具仅为递交前辅助自查，不构成法律意见，不替代评标委员会判定。详见 [`DISCLAIMER.md`](./DISCLAIMER.md)。
