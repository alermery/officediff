import unittest

from officediff import diff_files, render_html
from officediff.xlsx_diff import extract_sheets

from helpers import TmpCase, make_xlsx


class XlsxTests(TmpCase):
    def test_diff(self):
        old = make_xlsx(self.tmp / "old.xlsx", {
            "预算": [["科目", "预算", "实际"], ["差旅", 100, 90], ["市场", 200, 210], ["云资源", 300, 300]],
            "备注": [["说明"], ["旧表"]],
        })
        new = make_xlsx(self.tmp / "new.xlsx", {
            "预算": [["科目", "预算", "实际"], ["差旅", 100, 150], ["市场", 200, 210],
                     ["培训", 50, 48], ["云资源", 300, 300]],
            "计划": [["事项"], ["A"]],
        })
        report = diff_files(old, new)
        self.assertEqual([s.name for s in report.sections],
                         ["工作表 · 预算", "工作表 · 计划", "工作表 · 备注"])
        self.assertEqual([s.status for s in report.sections], ["changed", "added", "removed"])
        budget = report.sections[0].table
        self.assertEqual([r.kind for r in budget.rows],
                         ["equal", "replace", "equal", "insert", "equal"])
        ins = next(r for r in budget.rows if r.kind == "insert")
        self.assertEqual(ins.new_no, 4)
        self.assertEqual(ins.new, ["培训", "50", "48"])
        s = report.stats
        self.assertEqual((s.changed, s.added, s.removed, s.unchanged), (1, 3, 2, 3))
        html = render_html(report)
        self.assertIn("tno", html)
        self.assertIn(">A</th>", html)
        self.assertIn("旧版本没有这部分内容", html)

    def test_extract(self):
        path = make_xlsx(self.tmp / "a.xlsx", {"S": [["a", 1, 2.5], [None, None, None], ["b", 2]]})
        sheets = extract_sheets(path)
        self.assertEqual(list(sheets), ["S"])
        rows = sheets["S"]
        self.assertEqual(rows[0], (1, ["a", "1", "2.5"]))
        self.assertEqual(rows[1], (3, ["b", "2"]))
