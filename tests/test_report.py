# -*- coding: utf-8 -*-
"""报告渲染回归测试。"""
from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

import render_report  # noqa: E402

CHECK = {
    "schema": "tender-darkbid-inspector/report@1",
    "project": "××市智慧园区运维服务采购项目",
    "generated_at": "2026-12-22T15:40:00+08:00",
    "files": {
        "tender": {"name": "招标文件-脱敏样例.docx"},
        "bid": {"name": "暗标投标文件-违规样例.docx"},
    },
    "requirements": [
        {"id": "R1", "source": "第三章 3.2（1）", "quote": "暗标文件正文统一使用宋体小四（12pt），行距为 1.5 倍。",
         "criterion": "正文=宋体 12pt，1.5 倍行距", "status": "fail",
         "evidence": "全部 11 段正文为「微软雅黑 10.5pt」，行距 1.0 倍；第 2 段「我公司（××建设集团有限公司…」",
         "finding": "字体字号行距均不符合要求", "fix": "正文统一改为宋体小四、1.5 倍行距"},
        {"id": "R2", "source": "第三章 3.2（2）", "quote": "页边距上下左右均为 2.5 厘米。", "status": "fail",
         "evidence": "page_setup.margins_cm 上下左右均为 2.0cm", "fix": "调整为 2.5cm", "finding": "页边距不足"},
        {"id": "R3", "source": "第三章 3.2（3）", "quote": "不得设置页眉；页脚仅居中显示页码。", "status": "fail",
         "evidence": "word/header1.xml 含文字「××建设集团有限公司」；页脚有 PAGE 域（居中）",
         "fix": "清空页眉", "finding": "页眉出现单位名称"},
        {"id": "R4", "source": "第三章 3.2（5）", "quote": "不得混入商务、资格及报价材料。", "status": "fail",
         "evidence": "第 11 段「附：投标函、开标一览表、分项报价表…」", "fix": "删除商务材料", "finding": "混入商务材料"},
        {"id": "R5", "source": "第三章 3.2（6）", "quote": "暗标文件总页数不超过 100 页。", "status": "manual",
         "evidence": "app.xml Pages=8（可能过期），需在 Word 中确认", "fix": "打开文档确认实际页数"},
        {"id": "R6", "source": "通用", "quote": "（招标文件未要求的示例项）", "status": "na",
         "evidence": "不适用", "fix": ""},
    ],
    "redlines": [
        {"id": "B1", "layer": "B", "source": "暗标通用红线", "quote": "不得出现可识别投标人身份的信息",
         "status": "fail", "evidence": "第 2 段含「××建设集团有限公司」与信用代码 91110000MA01ABCD2X",
         "finding": "正文出现投标人单位名称与信用代码", "fix": "删除或脱敏"},
        {"id": "C1", "layer": "C", "source": "暗标通用红线", "quote": "文档属性不得含投标人信息",
         "status": "fail", "evidence": "author=VendorAdmin, company=××建设集团有限公司, last_modified_by=李工",
         "finding": "文档属性含作者与公司信息", "fix": "清除文档属性"},
        {"id": "C2", "layer": "C", "source": "暗标通用红线", "quote": "不得保留修订/批注/隐藏文字",
         "status": "fail", "evidence": "修订 插入1/删除1；批注 1 条（作者：李工）；隐藏文字「项目联系人：张某某 13800000000」",
         "finding": "存在可还原身份的信息", "fix": "接受修订、删除批注与隐藏文字"},
        {"id": "D1", "layer": "D", "source": "招标文件 3.2（5）", "status": "fail",
         "evidence": "正文含「投标函、开标一览表、分项报价表」", "finding": "暗标混入商务材料", "fix": "移出"},
        {"id": "C3", "layer": "C", "source": "暗标通用红线", "quote": "超链接不得不当外链",
         "status": "na", "evidence": "—", "fix": ""},
    ],
    "manual_checks": [
        {"id": "M1", "item": "页眉是否为空", "reason": "扫描版 PDF，无文本层", "suggestion": "目视核对每页页眉"}
    ],
    "notes": ["本样例对应 assets/demo 下的脱敏样例"],
}


class ReportTest(unittest.TestCase):
    def setUp(self):
        self.md = render_report.render(CHECK)

    def test_counts_exclude_manual_from_pass(self):
        # fail: R1,R2,R3,R4,B1,C1,C2,D1 = 8 ; manual: R5 = 1 ; na: R6,C3 = 2 ; pass: 0
        self.assertIn("**不通过 8 项 · 待人工核 1 项 · 通过 0 项 · 不适用 2 项**（共 11 项）", self.md)

    def test_sections_present(self):
        for title in ("# 清标检查报告", "## 结论", "## 一、不通过清单（先处理）",
                      "## 二、待人工核清单", "## 三、逐项检查表（招标文件格式要求）",
                      "## 四、通用红线检查", "## 五、统计", "## 六、说明"):
            self.assertIn(title, self.md)

    def test_fail_first_message(self):
        self.assertIn("存在不通过项，递交前必须处理", self.md)
        self.assertIn("待人工核不等于通过", self.md)

    def test_manual_list_contains_both_sources(self):
        self.assertIn("R5", self.md)
        self.assertIn("M1", self.md)
        self.assertIn("扫描版 PDF，无文本层", self.md)

    def test_pipe_escaped(self):
        check = {"requirements": [{"id": "R1", "status": "fail", "evidence": "a|b", "quote": "x|y"}]}
        md = render_report.render(check)
        self.assertIn("a\\|b", md)
        self.assertNotIn("| a|b |", md)

    def test_invalid_status_becomes_manual(self):
        check = {"requirements": [{"id": "R1", "status": "unknown", "evidence": "?"}]}
        md = render_report.render(check)
        self.assertIn("不通过 0 项 · 待人工核 1 项", md)

    def test_all_pass_message(self):
        check = {"requirements": [{"id": "R1", "status": "pass", "evidence": "宋体 12pt"}]}
        md = render_report.render(check)
        self.assertIn("已检查项均通过", md)
        self.assertIn("不替代评标委员会判定", md)

    def test_cli_writes_file(self):
        with tempfile.TemporaryDirectory() as td:
            src = os.path.join(td, "check.json")
            dst = os.path.join(td, "report.md")
            with open(src, "w", encoding="utf-8") as fh:
                json.dump(CHECK, fh, ensure_ascii=False)
            proc = subprocess.run(
                [sys.executable, str(ROOT / "scripts" / "render_report.py"), src, "-o", dst],
                capture_output=True, text=True,
            )
            self.assertEqual(proc.returncode, 0, proc.stderr)
            self.assertIn("不通过 8", proc.stdout)
            with open(dst, encoding="utf-8") as fh:
                content = fh.read()
            self.assertTrue(content.startswith("# 清标检查报告"))

    def test_cli_invalid_json(self):
        with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False, encoding="utf-8") as fh:
            fh.write("{bad json")
            path = fh.name
        try:
            proc = subprocess.run(
                [sys.executable, str(ROOT / "scripts" / "render_report.py"), path],
                capture_output=True, text=True,
            )
            self.assertEqual(proc.returncode, 2)
        finally:
            os.unlink(path)


if __name__ == "__main__":
    unittest.main()
