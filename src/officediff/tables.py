"""Row / cell level diff shared by docx tables and xlsx sheets."""
from __future__ import annotations

from typing import Optional, Sequence

from .diffcore import AlignItem, align, inline_diff, norm
from .models import CellDiff, InlineSeg, RowDiff, TableDiff

__all__ = ["diff_cells", "diff_rows", "rows_only_table"]


def _row_item(cells: Sequence[str]) -> AlignItem:
    normed = [norm(c) for c in cells]
    return AlignItem(tuple(normed), " | ".join(normed), "row")


def _no(numbers: Optional[Sequence[int]], idx: Optional[int]) -> Optional[int]:
    if numbers is None or idx is None:
        return None
    return numbers[idx]


def diff_cells(old_cells: Sequence[str], new_cells: Sequence[str]) -> list[CellDiff]:
    """Pair cells by column position (grid semantics)."""
    n = max(len(old_cells), len(new_cells))
    out: list[CellDiff] = []
    for k in range(n):
        o = old_cells[k] if k < len(old_cells) else None
        w = new_cells[k] if k < len(new_cells) else None
        if o is None:
            out.append(CellDiff("insert", None, w, [InlineSeg("insert", w or "")]))
        elif w is None:
            out.append(CellDiff("delete", o, None, [InlineSeg("delete", o)]))
        elif norm(o) == norm(w):
            out.append(CellDiff("equal", o, w))
        else:
            out.append(CellDiff("replace", o, w, inline_diff(o, w)))
    return out


def diff_rows(old_rows: list[list[str]], new_rows: list[list[str]], *,
              old_nos: Optional[Sequence[int]] = None,
              new_nos: Optional[Sequence[int]] = None,
              row_numbers: bool = False,
              threshold: float = 0.4) -> TableDiff:
    ops = align([_row_item(r) for r in old_rows], [_row_item(r) for r in new_rows],
                threshold=threshold)
    rows: list[RowDiff] = []
    for op in ops:
        if op.kind == "equal":
            rows.append(RowDiff("equal", old=old_rows[op.old], new=new_rows[op.new],
                                old_no=_no(old_nos, op.old), new_no=_no(new_nos, op.new)))
        elif op.kind == "delete":
            rows.append(RowDiff("delete", old=old_rows[op.old],
                                old_no=_no(old_nos, op.old)))
        elif op.kind == "insert":
            rows.append(RowDiff("insert", new=new_rows[op.new],
                                new_no=_no(new_nos, op.new)))
        else:
            o, w = old_rows[op.old], new_rows[op.new]
            rows.append(RowDiff("replace", old=o, new=w, cells=diff_cells(o, w),
                                old_no=_no(old_nos, op.old), new_no=_no(new_nos, op.new)))
    kind = "replace" if any(r.kind != "equal" for r in rows) else "equal"
    return TableDiff(kind, rows=rows, old_rows=old_rows, new_rows=new_rows,
                     row_numbers=row_numbers)


def rows_only_table(rows: list[list[str]], *, kind: str,
                    nos: Optional[Sequence[int]] = None,
                    row_numbers: bool = False) -> TableDiff:
    """Build a whole-table diff for an added ("insert") or removed ("delete") table."""
    out: list[RowDiff] = []
    if kind == "insert":
        for idx, row in enumerate(rows):
            out.append(RowDiff("insert", new=row, cells=diff_cells([], row),
                               new_no=_no(nos, idx)))
    else:
        for idx, row in enumerate(rows):
            out.append(RowDiff("delete", old=row, cells=diff_cells(row, []),
                               old_no=_no(nos, idx)))
    return TableDiff(kind, rows=out,
                     old_rows=rows if kind == "delete" else None,
                     new_rows=rows if kind == "insert" else None,
                     row_numbers=row_numbers)
