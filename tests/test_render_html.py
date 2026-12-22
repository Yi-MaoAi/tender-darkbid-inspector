import json
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import render_html  # noqa: E402


class TestRenderHtml(unittest.TestCase):
    def test_sample_check_renders_all_items(self):
        data = json.loads((ROOT / "examples" / "sample-check.json").read_text(encoding="utf-8"))
        h = render_html.render(data)
        self.assertIn("<!DOCTYPE html>", h)
        self.assertIn("清标检查报告", h)
        ids = [r["id"] for r in data["requirements"]] + [r["id"] for r in data["redlines"]]
        for i in ids:
            self.assertIn(f'<span class="idchip">{i}</span>', h)
        # 卡片数 = 全部项 + 不通过区/待人工核区重复展示
        st = [r["status"] for r in data["requirements"] + data["redlines"]]
        self.assertEqual(h.count("<details"), len(ids) + st.count("fail") + st.count("manual"))
        self.assertIn('class="kpi fail"', h)
        self.assertNotIn("<script", h.lower())

    def test_unknown_status_degrades_to_manual(self):
        h = render_html.render({
            "project": "P",
            "generated_at": "2026-01-01T00:00:00",
            "files": {},
            "requirements": [{"id": "R1", "status": "ok?"}],
            "redlines": [],
            "notes": [],
        })
        self.assertIn('<span class="pill manual">待人工核</span>', h)
        self.assertIn('class="card manual"', h)
        self.assertNotIn(">通过</span>", h)

    def test_escape_and_br(self):
        h = render_html.render({
            "project": "<b>项目</b>",
            "requirements": [{"id": "R1", "status": "fail", "evidence": "第一行\n<script>x</script>",
                              "quote": "a|b", "fix": "<img>"}],
            "redlines": [],
        })
        self.assertIn("&lt;b&gt;项目&lt;/b&gt;", h)
        self.assertIn("第一行<br>&lt;script&gt;x&lt;/script&gt;", h)
        self.assertNotIn("<script>", h)
        self.assertNotIn("<img>", h)
        self.assertIn("a|b", h)

    def test_statistics_counts(self):
        h = render_html.render({
            "requirements": [
                {"id": "R1", "status": "pass"},
                {"id": "R2", "status": "fail"},
                {"id": "R3", "status": "manual"},
            ],
            "redlines": [{"id": "B1", "layer": "B", "status": "pass"}],
        })
        self.assertIn('<div class="val">1</div><small>必须整改后复检</small>', h)
        self.assertIn("共 4 项", h)


if __name__ == "__main__":
    unittest.main()
