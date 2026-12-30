"""officediff — 人类可读的 Office 文件语义级对比（docx / pptx / xlsx）。"""
from __future__ import annotations

from pathlib import Path

from .models import (Block, BlockDiff, CellDiff, InlineSeg, Report, RowDiff,
                     Section, Stats, TableDiff)
from .render_html import iter_html, render_html, write_html
from .render_text import render_text

__version__ = "0.2.0"

__all__ = [
    "__version__", "diff_files", "diff_bytes", "render_html", "write_html", "iter_html",
    "render_text",
    "Block", "BlockDiff", "CellDiff", "InlineSeg", "Report", "RowDiff", "Section",
    "Stats", "TableDiff",
]

_KINDS = {".docx": "docx", ".pptx": "pptx", ".xlsx": "xlsx"}


def diff_files(old_path, new_path) -> Report:
    """Compare two Office files of the same type and return a Report."""
    old, new = Path(old_path), Path(new_path)
    kind = _KINDS.get(old.suffix.lower(), "")
    if kind == "" or _KINDS.get(new.suffix.lower(), "") != kind:
        raise ValueError("officediff 仅支持同类型的 .docx / .pptx / .xlsx 文件对比")
    if kind == "docx":
        from .docx_diff import diff_docx
        return diff_docx(old, new)
    if kind == "pptx":
        from .pptx_diff import diff_pptx
        return diff_pptx(old, new)
    from .xlsx_diff import diff_xlsx
    return diff_xlsx(old, new)


def diff_bytes(kind: str, old_bytes: bytes, new_bytes: bytes, *,
               old_name: str | None = None, new_name: str | None = None) -> Report:
    """Compare two in-memory Office files (used by the local add-in service)."""
    from io import BytesIO

    streams = (BytesIO(old_bytes), BytesIO(new_bytes))
    kwargs = {"old_name": old_name, "new_name": new_name}
    if kind == "docx":
        from .docx_diff import diff_docx
        return diff_docx(*streams, **kwargs)
    if kind == "pptx":
        from .pptx_diff import diff_pptx
        return diff_pptx(*streams, **kwargs)
    if kind == "xlsx":
        from .xlsx_diff import diff_xlsx
        return diff_xlsx(*streams, **kwargs)
    raise ValueError(f"不支持的格式：{kind!r}（仅支持 docx / pptx / xlsx）")
