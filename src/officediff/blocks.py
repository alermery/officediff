"""Block-level diff for the content stream of a docx body or a pptx slide."""
from __future__ import annotations

from .diffcore import AlignItem, align, inline_diff, norm
from .models import Block, BlockDiff, Stats
from .tables import diff_rows, rows_only_table

__all__ = ["table_text", "block_text", "block_key", "diff_blocks", "whole_blocks"]


def table_text(rows: list[list[str]]) -> str:
    return "\n".join(" | ".join(norm(c) for c in r) for r in rows)


def block_text(block: Block) -> str:
    if block.kind == "table":
        return table_text(block.rows)
    return norm(block.text)


def block_key(block: Block):
    return (block.kind, block.style, block.level, block.indent, block_text(block))


def _item(block: Block) -> AlignItem:
    return AlignItem(block_key(block), block_text(block), block.kind)


def _style_change(old: Block, new: Block) -> str | None:
    parts: list[str] = []
    if old.style != new.style:
        parts.append(f"{old.style or '默认'} → {new.style or '默认'}")
    elif old.level != new.level:
        parts.append(f"标题级别 {old.level} → {new.level}")
    if old.indent != new.indent:
        parts.append(f"缩进 {old.indent} → {new.indent}")
    return "；".join(parts) or None


def diff_blocks(old_blocks: list[Block], new_blocks: list[Block], *,
                threshold: float = 0.45) -> tuple[list[BlockDiff], Stats]:
    ops = align([_item(b) for b in old_blocks], [_item(b) for b in new_blocks],
                threshold=threshold)
    out: list[BlockDiff] = []
    stats = Stats()
    for op in ops:
        if op.kind == "equal":
            o, w = old_blocks[op.old], new_blocks[op.new]
            td = diff_rows(o.rows, w.rows) if o.kind == "table" else None
            out.append(BlockDiff("equal", o, w, table=td))
            stats.add("equal", len(o.rows) if td is not None else 1)
        elif op.kind == "delete":
            o = old_blocks[op.old]
            td = rows_only_table(o.rows, kind="delete") if o.kind == "table" else None
            out.append(BlockDiff("delete", old=o, table=td))
            stats.add("delete", len(o.rows) if td is not None else 1)
        elif op.kind == "insert":
            w = new_blocks[op.new]
            td = rows_only_table(w.rows, kind="insert") if w.kind == "table" else None
            out.append(BlockDiff("insert", new=w, table=td))
            stats.add("insert", len(w.rows) if td is not None else 1)
        else:  # replace
            o, w = old_blocks[op.old], new_blocks[op.new]
            if o.kind == "table" and w.kind == "table":
                td = diff_rows(o.rows, w.rows)
                out.append(BlockDiff("replace", o, w, table=td))
                for rd in td.rows:
                    stats.add(rd.kind)
            else:
                out.append(BlockDiff("replace", o, w,
                                     inline=inline_diff(o.text, w.text),
                                     style_change=_style_change(o, w)))
                stats.add("replace")
    return out, stats


def whole_blocks(blocks: list[Block], kind: str) -> tuple[list[BlockDiff], Stats]:
    """Wrap an entire block list as inserted ("insert") or deleted ("delete")."""
    out: list[BlockDiff] = []
    stats = Stats()
    for b in blocks:
        if kind == "insert":
            td = rows_only_table(b.rows, kind="insert") if b.kind == "table" else None
            out.append(BlockDiff("insert", new=b, table=td))
        else:
            td = rows_only_table(b.rows, kind="delete") if b.kind == "table" else None
            out.append(BlockDiff("delete", old=b, table=td))
        stats.add(kind, len(b.rows) if td is not None else 1)
    return out, stats
