import unittest

from officediff import diff_files, render_html
from officediff.pptx_diff import extract_slides

from helpers import TmpCase, make_pptx


class PptxTests(TmpCase):
    def test_diff(self):
        old = make_pptx(self.tmp / "old.pptx", [
            ("封面", ["副标题 A"]),
            ("核心数据", ["营收 100 万元", "客户 10 家"]),
            ("渠道进展", ["三家代理商签约"]),
        ])
        new = make_pptx(self.tmp / "new.pptx", [
            ("封面", ["副标题 A"]),
            ("核心数据", ["营收 120 万元", "客户 10 家", "新增要点"]),
            ("组织调整", ["华东华南拆分"]),
        ])
        report = diff_files(old, new)
        self.assertEqual([s.status for s in report.sections],
                         ["unchanged", "changed", "added", "removed"])
        self.assertEqual(report.sections[0].name, "幻灯片 1 · 封面")
        s = report.stats
        self.assertEqual((s.changed, s.added, s.removed, s.unchanged), (1, 3, 2, 4))
        html = render_html(report)
        self.assertIn("幻灯片 3 · 组织调整", html)
        self.assertIn("st-added", html)

    def test_extract(self):
        old = make_pptx(self.tmp / "x.pptx", [("封面", [(0, "一级要点"), (1, "二级要点")])])
        slides = extract_slides(old)
        self.assertEqual(len(slides), 1)
        self.assertEqual(slides[0].title, "封面")
        self.assertEqual(slides[0].blocks[0].style, "title")
        self.assertEqual(slides[0].blocks[1].indent, 0)
        self.assertEqual(slides[0].blocks[2].indent, 1)
        self.assertTrue(slides[0].blocks[1].meta.get("bullet"))
