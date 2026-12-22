# -*- coding: utf-8 -*-
"""提取器回归测试：python -m unittest discover -s tests"""
from __future__ import annotations

import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(0, str(ROOT / "tests"))

import extract  # noqa: E402
from fixtures import make_jpeg_with_exif, make_pdf_bytes  # noqa: E402

DEMO = ROOT / "assets" / "demo"


class DocxDemoTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tender = extract.extract_file(str(DEMO / "招标文件-脱敏样例.docx"))
        cls.ok = extract.extract_file(str(DEMO / "暗标投标文件-合规样例.docx"))
        cls.bad = extract.extract_file(str(DEMO / "暗标投标文件-违规样例.docx"))

    def test_tender_requirements_text(self):
        text = self.tender["text"]
        self.assertIn("宋体小四", text)
        self.assertIn("1.5 倍", text)
        self.assertIn("2.5 厘米", text)
        self.assertIn("不得设置页眉", text)
        self.assertIn("统一社会信用代码", text)
        self.assertIn("不超过 100 页", text)
        levels = [h["text"] for h in self.tender["docx"]["headings"]]
        self.assertIn("3.2 暗标制作要求", levels)

    def test_ok_bid_baseline(self):
        d = self.ok["docx"]
        self.assertEqual(d["page_setup"]["paper"], "A4")
        self.assertAlmostEqual(d["page_setup"]["margins_cm"]["top"], 2.5, places=2)
        self.assertEqual(d["stats"]["body_fonts"].get("宋体"), 6)
        self.assertEqual(d["stats"]["sizes_pt"].get("12.0"), 6)
        self.assertTrue(all("1.0倍" != k for k in d["stats"]["line_spacing"]))
        self.assertIn("1.5倍", d["stats"]["line_spacing"])
        self.assertEqual(d["headers"], [])
        self.assertTrue(d["has_page_number_field"])
        self.assertEqual(d["hidden_text"], [])
        self.assertEqual(d["revisions"]["insertions"], 0)
        self.assertEqual(d["comments"], [])
        self.assertEqual(d["links"], [])
        self.assertIsNone(self.ok["metadata"].get("author"))
        self.assertIsNone(self.ok["metadata"].get("company"))
        self.assertTrue(self.ok["text_extractable"])

    def test_bad_bid_violations_extracted(self):
        d = self.bad["docx"]
        # 格式
        self.assertAlmostEqual(d["page_setup"]["margins_cm"]["top"], 2.0, places=2)
        self.assertEqual(d["stats"]["fonts"], {"微软雅黑": 11})
        self.assertIn("10.5", d["stats"]["sizes_pt"])
        self.assertIn("1.0倍", d["stats"]["line_spacing"])
        # 页眉身份
        self.assertEqual(d["headers"][0]["text"], "××建设集团有限公司")
        self.assertTrue(d["has_page_number_field"])
        # 正文身份
        self.assertIn("91110000MA01ABCD2X", self.bad["text"])
        self.assertIn("××建设集团有限公司", self.bad["text"])
        # 隐藏文字 / 修订 / 批注 / 超链接
        self.assertEqual(d["hidden_text"][0]["paragraph"], 5)
        self.assertIn("13800000000", d["hidden_text"][0]["text"])
        self.assertEqual(d["revisions"]["insertions"], 1)
        self.assertEqual(d["revisions"]["deletions"], 1)
        self.assertEqual([c["author"] for c in d["comments"]], ["李工"])
        self.assertEqual(d["links"][0]["url"], "mailto:bid@example.com")
        # 元数据
        m = self.bad["metadata"]
        self.assertEqual(m["author"], "VendorAdmin")
        self.assertEqual(m["last_modified_by"], "李工")
        self.assertEqual(m["company"], "××建设集团有限公司")
        self.assertEqual(m["revision"], "7")
        # 混入商务材料
        self.assertIn("开标一览表", self.bad["text"])
        # full_text 含页眉/批注/隐藏文字
        for token in ("【页眉】", "【批注】", "【隐藏文字】"):
            self.assertIn(token, self.bad["full_text"])

    def test_demo_is_deterministic(self):
        again = extract.extract_file(str(DEMO / "暗标投标文件-违规样例.docx"))
        self.assertEqual(again["file"]["sha256"], self.bad["file"]["sha256"])
        self.assertEqual(again["text"], self.bad["text"])


class PdfTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        path = os.path.join(cls.tmp.name, "sample.pdf")
        with open(path, "wb") as fh:
            fh.write(make_pdf_bytes())
        cls.res = extract.extract_file(path)

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def test_meta_pages(self):
        self.assertEqual(self.res["format"], "pdf")
        self.assertEqual(self.res["pdf"]["pages"], 2)
        m = self.res["metadata"]
        self.assertEqual(m["author"], "ZhongJian Group")
        self.assertEqual(m["title"], "Secret Doc")
        self.assertEqual(m["producer"], "TestGen")
        self.assertEqual(m["creator"], "VendorAdmin")

    def test_page_size_and_fonts(self):
        sz = self.res["pdf"]["page_sizes"][0]
        self.assertAlmostEqual(sz["width_cm"], 21.0, delta=0.05)
        self.assertAlmostEqual(sz["height_cm"], 29.7, delta=0.05)
        fonts = self.res["pdf"]["fonts"]
        helv = [f for f in fonts if f["name"] == "Helvetica"]
        self.assertTrue(helv and helv[0]["embedded"] is False)
        simsun = [f for f in fonts if f["name"] == "SimSun"]
        self.assertTrue(simsun and simsun[0]["embedded"] is True)

    def test_text_extraction(self):
        self.assertTrue(self.res["text_extractable"])
        t = self.res["text"]
        self.assertIn("Hello Tender", t)
        self.assertIn("Second page text", t)
        self.assertIn("中文AB", t)  # ToUnicode bfchar + bfrange


class JpegExifTest(unittest.TestCase):
    def test_exif_extract(self):
        data = make_jpeg_with_exif("Zhang Wei", "Canon")
        exif = extract.jpeg_exif(data)
        self.assertEqual(exif.get("artist"), "Zhang Wei")
        self.assertEqual(exif.get("make"), "Canon")

    def test_not_jpeg(self):
        self.assertEqual(extract.jpeg_exif(b"not a jpeg"), {})


class MiscTest(unittest.TestCase):
    def test_txt_demo(self):
        res = extract.extract_file(str(DEMO / "暗标投标文件-违规样例.txt"))
        self.assertEqual(res["format"], "text")
        self.assertIn("91110000MA01ABCD2X", res["text"])
        self.assertTrue(res["text_extractable"])

    def test_unsupported_ext(self):
        with tempfile.NamedTemporaryFile(suffix=".bin", delete=False) as fh:
            fh.write(b"\x00\x01")
            path = fh.name
        try:
            res = extract.extract_file(path)
            self.assertEqual(res["format"], "unknown")
            self.assertFalse(res["text_extractable"])
            self.assertTrue(res["warnings"])
        finally:
            os.unlink(path)

    def test_corrupt_docx(self):
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as fh:
            fh.write(b"not a zip")
            path = fh.name
        try:
            res = extract.extract_file(path)
            self.assertEqual(res["format"], "docx")
            self.assertFalse(res["text_extractable"])
            self.assertTrue(res["warnings"])
        finally:
            os.unlink(path)

    def test_cli_missing_file(self):
        proc = subprocess.run(
            [sys.executable, str(ROOT / "scripts" / "extract.py"), "no-such-file.docx"],
            capture_output=True, text=True,
        )
        self.assertEqual(proc.returncode, 2)

    def test_cli_output_file(self):
        with tempfile.TemporaryDirectory() as td:
            out = os.path.join(td, "t.json")
            proc = subprocess.run(
                [sys.executable, str(ROOT / "scripts" / "extract.py"),
                 str(DEMO / "招标文件-脱敏样例.docx"), "-o", out],
                capture_output=True, text=True,
            )
            self.assertEqual(proc.returncode, 0, proc.stderr)
            self.assertTrue(os.path.isfile(out))
            import json
            with open(out, encoding="utf-8") as fh:
                data = json.load(fh)
            self.assertEqual(data["schema"], "tender-darkbid-inspector/extract@1")


if __name__ == "__main__":
    unittest.main()
