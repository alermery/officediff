"""Data model shared by the differ modules and renderers."""
from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Any, Optional

__all__ = [
    "Block", "InlineSeg", "CellDiff", "RowDiff", "TableDiff",
    "BlockDiff", "Section", "Stats", "Report",
]


@dataclass(slots=True)
class Block:
    """One structural unit of a document body or slide."""

    kind: str                                   # "paragraph" | "table"
    text: str = ""
    style: str = ""                             # docx style name / pptx role ("title", "body")
    level: int = 0                              # heading level (1-6); 0 = body text
    indent: int = 0                             # list / bullet level; 0 = not a list item
    rows: list[list[str]] = field(default_factory=list)   # table rows (when kind == "table")
    meta: dict[str, Any] = field(default_factory=dict)    # e.g. {"bullet": True} for pptx


@dataclass(slots=True)
class InlineSeg:
    kind: str                                   # "equal" | "insert" | "delete"
    text: str


@dataclass(slots=True)
class CellDiff:
    kind: str                                   # "equal" | "replace" | "insert" | "delete"
    old: Optional[str] = None
    new: Optional[str] = None
    inline: list[InlineSeg] = field(default_factory=list)


@dataclass(slots=True)
class RowDiff:
    kind: str                                   # "equal" | "replace" | "insert" | "delete"
    old: Optional[list[str]] = None
    new: Optional[list[str]] = None
    cells: list[CellDiff] = field(default_factory=list)
    old_no: Optional[int] = None
    new_no: Optional[int] = None


@dataclass(slots=True)
class TableDiff:
    kind: str                                   # "equal" | "replace" | "insert" | "delete"
    rows: list[RowDiff] = field(default_factory=list)
    old_rows: Optional[list[list[str]]] = None
    new_rows: Optional[list[list[str]]] = None
    row_numbers: bool = False                   # show row-number gutter (xlsx)


@dataclass(slots=True)
class BlockDiff:
    kind: str                                   # "equal" | "replace" | "insert" | "delete"
    old: Optional[Block] = None
    new: Optional[Block] = None
    inline: list[InlineSeg] = field(default_factory=list)
    style_change: Optional[str] = None
    table: Optional[TableDiff] = None


@dataclass(slots=True)
class Section:
    kind: str                                   # "doc" | "slide" | "sheet"
    name: str
    status: str                                 # "changed" | "added" | "removed" | "unchanged"
    blocks: list[BlockDiff] = field(default_factory=list)
    table: Optional[TableDiff] = None


@dataclass(slots=True)
class Stats:
    changed: int = 0
    added: int = 0
    removed: int = 0
    unchanged: int = 0

    def add(self, kind: str, n: int = 1) -> None:
        if kind == "equal":
            self.unchanged += n
        elif kind == "replace":
            self.changed += n
        elif kind == "insert":
            self.added += n
        elif kind == "delete":
            self.removed += n
        else:
            raise ValueError(f"unknown diff kind: {kind!r}")

    def merge(self, other: "Stats") -> None:
        self.changed += other.changed
        self.added += other.added
        self.removed += other.removed
        self.unchanged += other.unchanged

    @property
    def diff_count(self) -> int:
        return self.changed + self.added + self.removed


@dataclass(slots=True)
class Report:
    kind: str                                   # "docx" | "pptx" | "xlsx"
    old_path: str
    new_path: str
    old_name: str
    new_name: str
    sections: list[Section] = field(default_factory=list)
    stats: Stats = field(default_factory=Stats)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)
