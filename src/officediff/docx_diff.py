"""DOCX extraction (stdlib streaming XML, no python-docx) + diff."""
from __future__ import annotations

import re
import zipfile
import xml.etree.ElementTree as ET

from .blocks import diff_blocks
from .diffcore import norm, src_label, src_name
from .models import Block, Report, Section

__all__ = ["extract_docx", "diff_docx"]

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_WP = _W + "p"
_WTBL = _W + "tbl"
_WT = _W + "t"
_WTAB = _W + "tab"
_WBR = _W + "br"
_WCR = _W + "cr"
_WNBH = _W + "noBreakHyphen"
_HEADING_RE = re.compile(r"^heading\s*(\d)", re.IGNORECASE)


def _document_member(zf: zipfile.ZipFile) -> str:
    names = zf.namelist()
    if "word/document.xml" in names:
        return "word/document.xml"
    for name in names:
        if name.startswith("word/") and name.endswith("document.xml"):
            return name
    raise ValueError("不是有效的 docx 文件：缺少 word/document.xml")


def _load_styles(zf: zipfile.ZipFile) -> dict[str, tuple[str, int]]:
    """styleId -> (raw style name, outline level)."""
    out: dict[str, tuple[str, int]] = {}
    try:
        data = zf.read("word/styles.xml")
    except KeyError:
        return out
    try:
        root = ET.fromstring(data)
    except ET.ParseError:
        return out
    for st in root.findall(_W + "style"):
        sid = st.get(_W + "styleId")
        if not sid:
            continue
        name_el = st.find(_W + "name")
        name = (name_el.get(_W + "val") if name_el is not None else "") or ""
        outline = 0
        ppr = st.find(_W + "pPr")
        if ppr is not None:
            ol = ppr.find(_W + "outlineLvl")
            if ol is not None:
                val = ol.get(_W + "val") or ""
                if val.isdigit() and int(val) < 9:
                    outline = int(val) + 1
        out[sid] = (name, outline)
    return out


def _nice_style(name: str) -> str:
    s = (name or "").strip()
    if not s:
        return ""
    m = _HEADING_RE.match(s)
    if m:
        return f"Heading {m.group(1)}"
    if s.lower() in ("title", "subtitle", "normal"):
        return s[0].upper() + s[1:]
    return s


def _is_list_style(name: str) -> bool:
    low = (name or "").lower()
    return (low.startswith("list bullet") or low.startswith("list number")
            or "项目符号" in name or "列表编号" in name)


def _para_text(p) -> str:
    parts: list[str] = []
    for el in p.iter():
        tag = el.tag
        if tag == _WT:
            parts.append(el.text or "")
        elif tag == _WTAB:
            parts.append("\t")
        elif tag == _WBR or tag == _WCR:
            parts.append("\n")
        elif tag == _WNBH:
            parts.append("-")
    return "".join(parts)


def _paragraph_block(p, styles: dict[str, tuple[str, int]]) -> Block | None:
    text = _para_text(p).strip()
    if not text:
        return None
    style_id = ""
    level = 0
    indent = 0
    ppr = p.find(_W + "pPr")
    if ppr is not None:
        ps = ppr.find(_W + "pStyle")
        if ps is not None:
            style_id = ps.get(_W + "val") or ""
        num_pr = ppr.find(_W + "numPr")
        if num_pr is not None:
            num_id = num_pr.find(_W + "numId")
            if num_id is not None and (num_id.get(_W + "val") or "") not in ("", "0"):
                indent = 1
                ilvl = num_pr.find(_W + "ilvl")
                if ilvl is not None and (ilvl.get(_W + "val") or "").isdigit():
                    indent = int(ilvl.get(_W + "val")) + 1
        ol = ppr.find(_W + "outlineLvl")
        if ol is not None:
            val = ol.get(_W + "val") or ""
            if val.isdigit() and int(val) < 9:
                level = int(val) + 1
    raw_name, style_outline = styles.get(style_id, ("", 0))
    name = _nice_style(raw_name)
    if level == 0:
        m = _HEADING_RE.match(raw_name.strip()) if raw_name else None
        if m:
            level = int(m.group(1))
        elif style_outline:
            level = style_outline
    if level == 0 and indent == 0 and _is_list_style(raw_name):
        indent = 1
    return Block("paragraph", text=text, style=name, level=level, indent=indent)


def _cell_text(tc) -> str:
    parts: list[str] = []
    for p in tc.iter(_WP):
        t = norm(_para_text(p))
        if t:
            parts.append(t)
    return " ".join(parts)


def _table_rows(tbl) -> list[list[str]]:
    rows: list[list[str]] = []
    for tr in tbl.findall(_W + "tr"):
        cells: list[str] = []
        for tc in tr.findall(_W + "tc"):
            span = 1
            skip = False
            tcpr = tc.find(_W + "tcPr")
            if tcpr is not None:
                gs = tcpr.find(_W + "gridSpan")
                if gs is not None:
                    val = gs.get(_W + "val") or ""
                    if val.isdigit() and 1 < int(val) <= 64:
                        span = int(val)
                vm = tcpr.find(_W + "vMerge")
                if vm is not None and (vm.get(_W + "val") or "") in ("", "continue"):
                    skip = True
            cells.append("" if skip else _cell_text(tc))
            if span > 1:
                cells.extend([""] * (span - 1))
        while cells and cells[-1] == "":
            cells.pop()
        if cells:
            rows.append(cells)
    return rows


def _drop(stack: list[ET.Element], elem: ET.Element) -> None:
    if stack:
        try:
            stack[-1].remove(elem)
        except ValueError:
            pass
    elem.clear()


def extract_docx(path) -> list[Block]:
    """Stream word/document.xml and return the block stream.

    Blocks are removed from the parse tree as soon as they are consumed, so
    peak memory stays proportional to the largest single block, not the file.
    """
    try:
        zf = zipfile.ZipFile(path)
    except zipfile.BadZipFile as exc:
        raise ValueError(f"不是有效的 docx 文件（{src_label(path)}）") from exc
    blocks: list[Block] = []
    with zf:
        styles = _load_styles(zf)
        member = _document_member(zf)
        with zf.open(member) as fp:
            p_depth = 0
            tbl_depth = 0
            stack: list[ET.Element] = []
            for event, elem in ET.iterparse(fp, events=("start", "end")):
                if event == "start":
                    stack.append(elem)
                    tag = elem.tag
                    if tag == _WP:
                        p_depth += 1
                    elif tag == _WTBL:
                        tbl_depth += 1
                    continue
                stack.pop()
                tag = elem.tag
                if tag == _WP:
                    p_depth -= 1
                    if p_depth == 0 and tbl_depth == 0:
                        block = _paragraph_block(elem, styles)
                        if block is not None:
                            blocks.append(block)
                        _drop(stack, elem)
                elif tag == _WTBL:
                    tbl_depth -= 1
                    if tbl_depth == 0 and p_depth == 0:
                        rows = _table_rows(elem)
                        if rows:
                            blocks.append(Block("table", rows=rows))
                        _drop(stack, elem)
    return blocks


def diff_docx(old, new, *, old_name: str | None = None,
              new_name: str | None = None) -> Report:
    old_blocks = extract_docx(old)
    new_blocks = extract_docx(new)
    block_diffs, stats = diff_blocks(old_blocks, new_blocks)
    status = "changed" if any(bd.kind != "equal" for bd in block_diffs) else "unchanged"
    section = Section("doc", "正文", status, blocks=block_diffs)
    return Report("docx", src_label(old), src_label(new),
                  old_name or src_name(old, "old.docx"),
                  new_name or src_name(new, "new.docx"), [section], stats)
