"""Alignment and inline diff primitives (stdlib only, low-memory)."""
from __future__ import annotations

import re
from array import array
from bisect import bisect_left
from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any, Callable, Hashable, Optional

from .models import InlineSeg

__all__ = ["AlignItem", "AlignOp", "Dice", "align", "inline_diff", "norm", "src_name", "src_label"]

_WS_RE = re.compile(r"\s+")
# Latin words (incl. Q4 / v2), numbers with thousand separators / decimals / percent, whitespace runs, then single chars (CJK)
_TOKEN_RE = re.compile(r"[A-Za-z0-9_]*[A-Za-z_][A-Za-z0-9_]*|\d[\d,]*(?:\.\d+)?%?|\s+|.", re.DOTALL)


def src_name(src, default: str) -> str:
    """Display name for a path or file-like source."""
    if isinstance(src, (str, Path)):
        return Path(src).name
    name = getattr(src, "name", None)
    if isinstance(name, str) and name:
        return Path(name).name
    return default


def src_label(src) -> str:
    """Human label used in error messages / Report paths."""
    return str(src) if isinstance(src, (str, Path)) else "memory"


def norm(text: Optional[str]) -> str:
    """Collapse whitespace; used for comparisons (never for display)."""
    if not text:
        return ""
    s = text.strip()
    if not s:
        return ""
    if ("  " in s or "\n" in s or "\t" in s or "\r" in s or "\u3000" in s):
        s = _WS_RE.sub(" ", s)
    return s


@dataclass(slots=True)
class AlignItem:
    """One unit to align. `key` detects exact matches, `text` drives similarity."""

    key: Hashable
    text: str
    kind: str = ""
    ref: Any = None


@dataclass(slots=True)
class AlignOp:
    kind: str                                   # "equal" | "replace" | "insert" | "delete"
    old: Optional[int] = None
    new: Optional[int] = None


class Dice:
    """Character-bigram Dice similarity with token-set caching."""

    __slots__ = ("_cache",)

    def __init__(self) -> None:
        self._cache: dict[str, frozenset[str]] = {}

    def tokens(self, text: str) -> frozenset[str]:
        cached = self._cache.get(text)
        if cached is None:
            low = text.lower()
            if len(low) < 2:
                cached = frozenset((low,)) if low else frozenset()
            else:
                cached = frozenset(low[i:i + 2] for i in range(len(low) - 1))
            self._cache[text] = cached
        return cached

    def __call__(self, a: str, b: str) -> float:
        if a == b:
            return 1.0
        if not a or not b:
            return 0.0
        ta, tb = self.tokens(a), self.tokens(b)
        if not ta or not tb:
            return 0.0
        return 2.0 * len(ta & tb) / (len(ta) + len(tb))


def align(old: list[AlignItem], new: list[AlignItem], *, threshold: float = 0.45,
          sim: Optional[Callable[[AlignItem, AlignItem], float]] = None,
          max_cells: int = 250_000) -> list[AlignOp]:
    """Align two sequences.

    Stage 1 anchors on keys unique in both sequences (patience diff, O(n log n)).
    Stage 2 re-aligns every gap between anchors with a similarity DP that pairs
    same-kind items whose Dice similarity is >= threshold. Gaps larger than
    max_cells degrade to a linear greedy pass to bound memory/time.
    """
    n, m = len(old), len(new)
    if n == 0:
        return [AlignOp("insert", None, j) for j in range(m)]
    if m == 0:
        return [AlignOp("delete", i, None) for i in range(n)]

    if sim is None:
        dice = Dice()

        def sim(a: AlignItem, b: AlignItem, _dice: Dice = dice) -> float:
            return _dice(a.text, b.text)

    anchors = _anchor_pairs([x.key for x in old], [x.key for x in new])
    ops: list[AlignOp] = []
    i = j = 0
    for ai, aj in anchors:
        if ai > i or aj > j:
            ops.extend(_align_hunk(old, new, i, ai, j, aj,
                                   sim=sim, threshold=threshold, max_cells=max_cells))
        ops.append(AlignOp("equal", ai, aj))
        i, j = ai + 1, aj + 1
    if i < n or j < m:
        ops.extend(_align_hunk(old, new, i, n, j, m,
                               sim=sim, threshold=threshold, max_cells=max_cells))
    return ops


def _anchor_pairs(old_keys, new_keys) -> list[tuple[int, int]]:
    """Patience-diff anchors: keys unique in both sequences, longest increasing run."""
    pos: dict = {}
    for j, k in enumerate(new_keys):
        if k in pos:
            pos[k] = -1                 # duplicated in new
        else:
            pos[k] = j
    seen: dict = {}
    for i, k in enumerate(old_keys):
        seen[k] = -1 if k in seen else i
    pairs: list[tuple[int, int]] = []
    for i, k in enumerate(old_keys):
        if seen.get(k) != i:
            continue
        j = pos.get(k, -1)
        if j >= 0:
            pairs.append((i, j))
    if not pairs:
        return []
    # longest increasing subsequence over the j values (bisect-based patience sorting)
    tails: list[int] = []
    tail_idx: list[int] = []
    prev: list[int] = [-1] * len(pairs)
    for idx, (_, j) in enumerate(pairs):
        p = bisect_left(tails, j)
        if p == len(tails):
            tails.append(j)
            tail_idx.append(idx)
        else:
            tails[p] = j
            tail_idx[p] = idx
        prev[idx] = tail_idx[p - 1] if p > 0 else -1
    out: list[tuple[int, int]] = []
    k = tail_idx[-1]
    while k != -1:
        out.append(pairs[k])
        k = prev[k]
    out.reverse()
    return out


def _align_hunk(old: list[AlignItem], new: list[AlignItem], i1: int, i2: int,
                j1: int, j2: int, *, sim, threshold: float, max_cells: int) -> list[AlignOp]:
    n, m = i2 - i1, j2 - j1
    if n * m > max_cells:
        return _align_greedy(old, new, i1, i2, j1, j2, sim=sim, threshold=threshold)

    width = m + 1
    prev = array("d", [0.0]) * width
    cur = array("d", [0.0]) * width
    back = bytearray((n + 1) * width)           # 1 = delete, 2 = insert, 3 = pair

    for ii in range(1, n + 1):
        o_item = old[i1 + ii - 1]
        cur[0] = 0.0
        base = ii * width
        for jj in range(1, m + 1):
            n_item = new[j1 + jj - 1]
            best = prev[jj]
            choice = 1
            left = cur[jj - 1]
            if left > best:
                best = left
                choice = 2
            if o_item.kind == n_item.kind:
                s = sim(o_item, n_item)
                if s >= threshold:
                    diag = prev[jj - 1] + 2.0 * s
                    if diag >= best:
                        best = diag
                        choice = 3
            cur[jj] = best
            back[base + jj] = choice
        prev, cur = cur, prev

    ops: list[AlignOp] = []
    ii, jj = n, m
    while ii > 0 or jj > 0:
        c = back[ii * width + jj] if (ii > 0 and jj > 0) else (1 if ii > 0 else 2)
        if ii > 0 and jj > 0 and c == 3:
            oi = i1 + ii - 1
            nj = j1 + jj - 1
            kind = "equal" if old[oi].key == new[nj].key else "replace"
            ops.append(AlignOp(kind, oi, nj))
            ii -= 1
            jj -= 1
        elif ii > 0 and (jj == 0 or c == 1):
            ops.append(AlignOp("delete", i1 + ii - 1, None))
            ii -= 1
        else:
            ops.append(AlignOp("insert", None, j1 + jj - 1))
            jj -= 1
    ops.reverse()
    return ops


def _align_greedy(old: list[AlignItem], new: list[AlignItem], i1: int, i2: int,
                  j1: int, j2: int, *, sim, threshold: float) -> list[AlignOp]:
    """Linear pass used for huge hunks (bounded time and memory)."""
    ops: list[AlignOp] = []
    i, j = i1, j1
    while i < i2 and j < j2:
        a, b = old[i], new[j]
        if a.kind == b.kind and sim(a, b) >= threshold:
            ops.append(AlignOp("equal" if a.key == b.key else "replace", i, j))
            i += 1
            j += 1
        elif (i2 - i) >= (j2 - j):
            ops.append(AlignOp("delete", i, None))
            i += 1
        else:
            ops.append(AlignOp("insert", None, j))
            j += 1
    while i < i2:
        ops.append(AlignOp("delete", i, None))
        i += 1
    while j < j2:
        ops.append(AlignOp("insert", None, j))
        j += 1
    return ops


def inline_diff(old_text: str, new_text: str) -> list[InlineSeg]:
    """Token-level inline diff: CJK per character, Latin per word."""
    if old_text == new_text:
        return [InlineSeg("equal", old_text)] if old_text else []
    a = _TOKEN_RE.findall(old_text)
    b = _TOKEN_RE.findall(new_text)
    sm = SequenceMatcher(None, a, b, autojunk=False)
    segs: list[InlineSeg] = []

    def push(kind: str, text: str) -> None:
        if not text:
            return
        if segs and segs[-1].kind == kind:
            segs[-1].text += text
        else:
            segs.append(InlineSeg(kind, text))

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            push("equal", "".join(a[i1:i2]))
        elif tag == "delete":
            push("delete", "".join(a[i1:i2]))
        elif tag == "insert":
            push("insert", "".join(b[j1:j2]))
        else:
            push("delete", "".join(a[i1:i2]))
            push("insert", "".join(b[j1:j2]))
    return segs
