import contextlib
import io
import json
import unittest
from pathlib import Path

import officediff
from officediff.cli import main

from helpers import TmpCase, make_docx


class CliTests(TmpCase):
    def setUp(self):
        super().setUp()
        self.a = make_docx(self.tmp / "a.docx", ["第一段 原文"])
        self.b = make_docx(self.tmp / "b.docx", ["第一段 修改后"])

    def test_html_output_and_exit_codes(self):
        out = self.tmp / "sub" / "report.html"
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            code = main([str(self.a), str(self.b), "-o", str(out)])
        self.assertEqual(code, 0)
        self.assertTrue(out.exists())
        html = out.read_text(encoding="utf-8")
        self.assertIn("<!doctype html>", html)
        self.assertIn("第一段", html)
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(main([str(self.a), str(self.b), "--fail-on-diff", "-o", str(self.tmp / "r.html")]), 1)
            self.assertEqual(main([str(self.a), str(self.a), "--fail-on-diff", "-o", str(self.tmp / "r2.html")]), 0)

    def test_no_unchanged_and_text(self):
        html = self.tmp / "only.html"
        with contextlib.redirect_stdout(io.StringIO()):
            main([str(self.a), str(self.b), "-o", str(html), "--no-unchanged"])
        self.assertNotIn('class="row r-equal"', html.read_text(encoding="utf-8"))
        txt = self.tmp / "report.txt"
        with contextlib.redirect_stdout(io.StringIO()):
            main([str(self.a), str(self.b), "-o", str(txt)])
        self.assertIn("修改 1", txt.read_text(encoding="utf-8"))

    def test_json_stdout(self):
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            code = main([str(self.a), str(self.b), "-f", "json"])
        self.assertEqual(code, 0)
        data = json.loads(buf.getvalue())
        self.assertEqual(data["kind"], "docx")
        self.assertEqual(data["stats"]["changed"], 1)
        self.assertIn("sections", data)

    def test_bad_inputs(self):
        err = io.StringIO()
        with contextlib.redirect_stderr(err):
            self.assertEqual(main([str(self.tmp / "missing.docx"), str(self.a)]), 3)
            txt = self.tmp / "a.txt"
            txt.write_text("x")
            self.assertEqual(main([str(txt), str(txt)]), 3)
            other = make_docx(self.tmp / "x.docx", ["x"])
            self.assertEqual(main([str(self.a), str(other), "-o", str(self.tmp / "o.html")]), 0)
        self.assertIn("不存在", err.getvalue())
        self.assertIn("不支持", err.getvalue())

    def test_version_and_type_mismatch(self):
        self.assertTrue(officediff.__version__)
        with self.assertRaises(ValueError):
            officediff.diff_files(self.a, self.tmp / "x.txt")
