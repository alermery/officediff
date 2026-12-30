from __future__ import annotations

import shutil
import tempfile
import unittest
from pathlib import Path

_TMP_BASE = Path(__file__).resolve().parent / "_tmp"


class TmpCase(unittest.TestCase):
    def setUp(self) -> None:
        _TMP_BASE.mkdir(parents=True, exist_ok=True)
        self.tmp = Path(tempfile.mkdtemp(dir=_TMP_BASE))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp, ignore_errors=True)


def make_docx(path, paragraphs, table=None):
    """paragraphs: list of str or (style, text) tuples; table: list of rows."""
    from docx import Document

    doc = Document()
    for spec in paragraphs:
        if isinstance(spec, str):
            doc.add_paragraph(spec)
        else:
            style, text = spec
            doc.add_paragraph(text, style=style)
    if table:
        tbl = doc.add_table(rows=len(table), cols=len(table[0]))
        for i, row in enumerate(table):
            for j, val in enumerate(row):
                tbl.cell(i, j).text = val
    doc.save(str(path))
    return path


def make_pptx(path, slides):
    """slides: list of (title, [text or (level, text), ...])."""
    from pptx import Presentation

    prs = Presentation()
    for title, items in slides:
        s = prs.slides.add_slide(prs.slide_layouts[1])
        s.shapes.title.text = title
        tf = s.placeholders[1].text_frame
        first = True
        for item in items:
            lvl, text = (0, item) if isinstance(item, str) else item
            if first:
                tf.text = text
                tf.paragraphs[0].level = lvl
                first = False
            else:
                p = tf.add_paragraph()
                p.text = text
                p.level = lvl
    prs.save(str(path))
    return path


def make_xlsx(path, sheets):
    """sheets: dict name -> list of rows."""
    from openpyxl import Workbook

    wb = Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(title=name)
        for row in rows:
            ws.append(list(row))
    wb.save(str(path))
    return path
