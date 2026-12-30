import unittest

from officediff import diff_files, render_html, render_text
from officediff.docx_diff import extract_docx

from helpers import TmpCase, make_docx


class DocxTests(TmpCase):
    def _pair(self):
        old = make_docx(self.tmp / "old.docx", [
            ("Heading 1", "一、整体表现"),
            "本季度营收 4,820 万元，同比增长 18%。",
            "将被删除的段落。",
            ("List Bullet", "旧要点"),
        ], table=[["指标", "值"], ["营收", "4820"], ["续约率", "88%"], ["满意度", "4.6"]])
        new = make_docx(self.tmp / "new.docx", [
            ("Heading 1", "一、整体表现"),
            "本季度营收 5,040 万元，同比增长 22%。",
            "全新增加的段落。",
            ("List Bullet", "新要点"),
        ], table=[["指标", "值"], ["营收", "5040"], ["续约率", "91%"], ["回款天数", "42"]])
        return old, new

    def test_extract(self):
        path = make_docx(self.tmp / "a.docx", [("Heading 1", "标题"), "正文", ("List Bullet", "要点")])
        blocks = extract_docx(path)
        self.assertEqual([b.kind for b in blocks], ["paragraph"] * 3)
        self.assertEqual((blocks[0].style, blocks[0].level), ("Heading 1", 1))
        self.assertEqual(blocks[1].level, 0)
        self.assertEqual(blocks[2].indent, 1)

    def test_identical(self):
        old, _ = self._pair()
        report = diff_files(old, old)
        self.assertEqual(report.stats.diff_count, 0)
        self.assertEqual(report.sections[0].status, "unchanged")
        html = render_html(report)
        self.assertIn("一致", html)
        self.assertNotIn('class="only-changes"', html)
        self.assertIn("一致", render_text(report))

    def test_changes(self):
        old, new = self._pair()
        report = diff_files(old, new)
        self.assertEqual(report.kind, "docx")
        self.assertEqual(report.sections[0].status, "changed")
        self.assertEqual((report.stats.changed, report.stats.added, report.stats.removed),
                         (4, 2, 2))
        changed = [bd for bd in report.sections[0].blocks if bd.kind != "equal"]
        kinds = sorted(bd.kind for bd in changed)
        self.assertEqual(kinds, ["delete", "insert", "replace", "replace", "replace"])
        para = next(bd for bd in changed if bd.kind == "replace" and bd.table is None)
        old_side = "".join(x.text for x in para.inline if x.kind != "insert")
        self.assertEqual(old_side, para.old.text)
        self.assertIn("delete", [x.kind for x in para.inline])
        table_bd = next(bd for bd in changed if bd.table is not None)
        row_kinds = [r.kind for r in table_bd.table.rows]
        self.assertEqual(row_kinds, ["equal", "replace", "replace", "insert", "delete"])

    def test_html_and_text(self):
        old, new = self._pair()
        report = diff_files(old, new)
        html = render_html(report)
        self.assertIn("<!doctype html>", html)
        self.assertIn('class="only-changes"', html)
        self.assertIn("r-replace", html)
        self.assertIn("<del>", html)
        self.assertIn("<ins>", html)
        self.assertIn('class="tbl"', html)
        self.assertIn("trow replace", html)
        self.assertIn("only-changes", html)
        small = render_html(report, include_unchanged=False)
        self.assertNotIn('class="row r-equal"', small)
        self.assertNotIn('class="only-changes"', small)
        self.assertLess(len(small), len(html))
        txt = render_text(report)
        self.assertIn("修改 4", txt)
        self.assertIn("[-4,820-]{+5,040+}", txt)

    def test_style_change_and_escaping(self):
        old = make_docx(self.tmp / "s1.docx", [("Heading 1", "计划"), "正文 <script>alert(1)</script>"])
        new = make_docx(self.tmp / "s2.docx", [("Heading 2", "计划"), "正文 <script>alert(2)</script>"])
        report = diff_files(old, new)
        self.assertEqual(report.stats.changed, 2)
        blocks = [bd for bd in report.sections[0].blocks if bd.kind == "replace"]
        self.assertIn("Heading 1 → Heading 2", blocks[0].style_change)
        html = render_html(report)
        self.assertNotIn("<script>alert", html)
        self.assertIn("&lt;script&gt;", html)
        self.assertIn("样式变更：Heading 1 → Heading 2", html)
