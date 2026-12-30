"""Plain-text report renderer (terminal friendly)."""
from __future__ import annotations

from .models import BlockDiff, InlineSeg, Report, TableDiff

__all__ = ["render_text"]

_STATUS = {"changed": "有修改", "added": "新增", "removed": "删除", "unchanged": "无变化"}


def _marked(segs: list[InlineSeg]) -> str:
    out: list[str] = []
    for s in segs:
        if s.kind == "delete":
            out.append("[-" + s.text + "-]")
        elif s.kind == "insert":
            out.append("{+" + s.text + "+}")
        else:
            out.append(s.text)
    return "".join(out)


def _text_blocks(blocks: list[BlockDiff], indent: str) -> list[str]:
    out: list[str] = []
    for bd in blocks:
        if bd.kind == "equal":
            continue
        if bd.table is not None:
            out.extend(_text_table(bd.table, indent))
            continue
        if bd.kind == "replace":
            line = indent + "~ " + _marked(bd.inline)
            if bd.style_change:
                line += "   （样式变更：" + bd.style_change + "）"
            out.append(line)
        elif bd.kind == "insert":
            out.append(indent + "+ " + bd.new.text)
        else:
            out.append(indent + "- " + bd.old.text)
    return out


def _text_table(td: TableDiff, indent: str) -> list[str]:
    out: list[str] = []
    if td.kind in ("insert", "delete"):
        mark = "+" if td.kind == "insert" else "-"
        word = "新增" if td.kind == "insert" else "删除"
        out.append(f"{indent}{mark} [{word}内容 · {len(td.rows)} 行]")
        for rd in td.rows:
            row = rd.new if td.kind == "insert" else rd.old
            out.append(f"{indent}  {mark} " + " | ".join(row or []))
        return out
    for rd in td.rows:
        if rd.kind == "equal":
            continue
        if rd.kind == "replace":
            cells: list[str] = []
            for cd in rd.cells:
                if cd.kind == "equal":
                    cells.append(cd.old or "")
                elif cd.kind == "replace":
                    cells.append(_marked(cd.inline))
                elif cd.kind == "insert":
                    cells.append("{+" + (cd.new or "") + "+}")
                else:
                    cells.append("[-" + (cd.old or "") + "-]")
            out.append(f"{indent}~ " + " | ".join(cells))
        elif rd.kind == "insert":
            out.append(f"{indent}+ " + " | ".join(rd.new or []))
        else:
            out.append(f"{indent}- " + " | ".join(rd.old or []))
    return out


def render_text(report: Report) -> str:
    s = report.stats
    lines: list[str] = [
        f"officediff · {report.kind}",
        f"  旧：{report.old_name}",
        f"  新：{report.new_name}",
        f"  统计：修改 {s.changed} · 新增 {s.added} · 删除 {s.removed} · 未变 {s.unchanged}",
    ]
    if s.diff_count == 0:
        lines += ["", "✓ 两份文件内容一致，没有差异。"]
        return "\n".join(lines)
    skipped = 0
    for sec in report.sections:
        if sec.status == "unchanged":
            skipped += 1
            continue
        lines.append("")
        lines.append(f"── {sec.name}｜{_STATUS[sec.status]} ──")
        if sec.table is not None:
            lines.extend(_text_table(sec.table, "  "))
        elif sec.status == "added":
            lines.extend(_text_table(sec.table, "  ") if sec.table is not None else
                         _added_blocks(sec.blocks, "  "))
        elif sec.status == "removed":
            lines.extend(_removed_blocks(sec.blocks, "  "))
        else:
            lines.extend(_text_blocks(sec.blocks, "  "))
    if skipped:
        lines += ["", f"（另有 {skipped} 个章节/幻灯片没有变化，已省略）"]
    return "\n".join(lines)


def _added_blocks(blocks: list[BlockDiff], indent: str) -> list[str]:
    out: list[str] = []
    for bd in blocks:
        if bd.kind == "equal":
            continue
        if bd.table is not None:
            out.extend(_text_table(bd.table, indent))
        elif bd.new is not None:
            out.append(indent + "+ " + bd.new.text)
    return out


def _removed_blocks(blocks: list[BlockDiff], indent: str) -> list[str]:
    out: list[str] = []
    for bd in blocks:
        if bd.kind == "equal":
            continue
        if bd.table is not None:
            out.extend(_text_table(bd.table, indent))
        elif bd.old is not None:
            out.append(indent + "- " + bd.old.text)
    return out
