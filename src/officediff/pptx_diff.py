"""PPTX extraction (stdlib streaming XML, no python-pptx) + diff."""
from __future__ import annotations

import posixpath
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass

from .blocks import block_key, block_text, diff_blocks, whole_blocks
from .diffcore import AlignItem, Dice, align, norm, src_label, src_name
from .models import Block, Report, Section, Stats

__all__ = ["extract_slides", "diff_pptx"]

_P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

_TITLE_TYPES = {"title", "ctrTitle"}
_NO_BULLET_TYPES = {"subTitle", "dt", "ftr", "sldNum"}


@dataclass(slots=True)
class _Slide:
    title: str
    blocks: list[Block]
    body_text: str

    def key(self):
        return (norm(self.title), tuple(block_key(b) for b in self.blocks))


def _rels_map(zf: zipfile.ZipFile, rels_member: str) -> dict[str, str]:
    try:
        root = ET.fromstring(zf.read(rels_member))
    except KeyError:
        return {}
    out: dict[str, str] = {}
    for rel in root:
        rid = rel.get("Id")
        target = rel.get("Target")
        if rid and target:
            out[rid] = target
    return out


def _slide_members(zf: zipfile.ZipFile) -> list[str]:
    members: list[str] = []
    try:
        pres = ET.fromstring(zf.read("ppt/presentation.xml"))
    except KeyError:
        pres = None
    if pres is not None:
        rels = _rels_map(zf, "ppt/_rels/presentation.xml.rels")
        lst = pres.find(_P + "sldIdLst")
        if lst is not None:
            for sid in lst.findall(_P + "sldId"):
                target = rels.get(sid.get(_R + "id") or "")
                if not target:
                    continue
                if target.startswith("/"):
                    member = target.lstrip("/")
                else:
                    member = posixpath.normpath(posixpath.join("ppt", target))
                members.append(member)
    if not members:
        slides = [n for n in zf.namelist()
                  if n.startswith("ppt/slides/slide") and n.endswith(".xml")]
        slides.sort(key=lambda n: int("".join(ch for ch in n.rsplit("/", 1)[-1] if ch.isdigit()) or 0))
        members = slides
    return members


def _a_para_text(p) -> str:
    parts: list[str] = []
    for el in p.iter():
        tag = el.tag
        if tag == _A + "t":
            parts.append(el.text or "")
        elif tag == _A + "br":
            parts.append("\n")
    return "".join(parts)


def _iter_shapes(root):
    for el in root:
        if el.tag == _P + "grpSp":
            yield from _iter_shapes(el)
        elif el.tag in (_P + "sp", _P + "graphicFrame"):
            yield el


def _parse_sp(sp):
    title = False
    is_ph = False
    ph_type = ""
    nv = sp.find(_P + "nvSpPr")
    if nv is not None:
        nvpr = nv.find(_P + "nvPr")
        if nvpr is not None:
            ph = nvpr.find(_P + "ph")
            if ph is not None:
                is_ph = True
                ph_type = ph.get("type") or "body"
                title = ph_type in _TITLE_TYPES
    tx = sp.find(_P + "txBody")
    if tx is None:
        return None
    top = left = 0
    sppr = sp.find(_P + "spPr")
    if sppr is not None:
        xfrm = sppr.find(_A + "xfrm")
        if xfrm is not None:
            off = xfrm.find(_A + "off")
            if off is not None:
                top = int(off.get("y") or 0)
                left = int(off.get("x") or 0)
    blocks: list[Block] = []
    for p in tx.findall(_A + "p"):
        text = _a_para_text(p).strip()
        if not text:
            continue
        ppr = p.find(_A + "pPr")
        lvl = 0
        bu_none = False
        has_bu = False
        if ppr is not None:
            lvl_attr = ppr.get("lvl") or ""
            if lvl_attr.isdigit():
                lvl = int(lvl_attr)
            if ppr.find(_A + "buNone") is not None:
                bu_none = True
            elif ppr.find(_A + "buChar") is not None or ppr.find(_A + "buAutoNum") is not None:
                has_bu = True
        if title:
            blocks.append(Block("paragraph", text=text, style="title", level=1))
        else:
            bullet = (not bu_none) and ((is_ph and ph_type not in _NO_BULLET_TYPES) or has_bu)
            blocks.append(Block("paragraph", text=text, style="body", level=0,
                                indent=lvl, meta={"bullet": bullet}))
    if not blocks:
        return None
    return (title, top, left, blocks)


def _parse_graphic_frame(gf):
    graphic = gf.find(_A + "graphic")
    if graphic is None:
        return None
    data = graphic.find(_A + "graphicData")
    if data is None:
        return None
    tbl = data.find(_A + "tbl")
    if tbl is None:
        return None
    rows: list[list[str]] = []
    for tr in tbl.findall(_A + "tr"):
        cells: list[str] = []
        for tc in tr.findall(_A + "tc"):
            parts: list[str] = []
            tx = tc.find(_A + "txBody")
            if tx is not None:
                for p in tx.findall(_A + "p"):
                    t = norm(_a_para_text(p))
                    if t:
                        parts.append(t)
            cells.append(" ".join(parts))
        while cells and cells[-1] == "":
            cells.pop()
        if cells:
            rows.append(cells)
    if not rows:
        return None
    top = left = 0
    xfrm = gf.find(_P + "xfrm")
    if xfrm is not None:
        off = xfrm.find(_A + "off")
        if off is not None:
            top = int(off.get("y") or 0)
            left = int(off.get("x") or 0)
    return (False, top, left, [Block("table", rows=rows)])


def _parse_slide(data: bytes) -> _Slide:
    root = ET.fromstring(data)
    csld = root.find(_P + "cSld")
    sptree = csld.find(_P + "spTree") if csld is not None else None
    shapes = []
    if sptree is not None:
        for el in _iter_shapes(sptree):
            item = _parse_sp(el) if el.tag == _P + "sp" else _parse_graphic_frame(el)
            if item is not None:
                shapes.append(item)
    shapes.sort(key=lambda s: (0 if s[0] else 1, s[1], s[2]))
    blocks: list[Block] = []
    for item in shapes:
        blocks.extend(item[3])
    title = norm(" ".join(b.text for b in blocks if b.style == "title"))
    body = "\n".join(block_text(b) for b in blocks if b.style != "title")
    return _Slide(title=title, blocks=blocks, body_text=body)


def extract_slides(path) -> list[_Slide]:
    try:
        zf = zipfile.ZipFile(path)
    except zipfile.BadZipFile as exc:
        raise ValueError(f"不是有效的 pptx 文件（{src_label(path)}）") from exc
    slides: list[_Slide] = []
    with zf:
        for member in _slide_members(zf):
            try:
                data = zf.read(member)
            except KeyError:
                continue
            try:
                slides.append(_parse_slide(data))
            except ET.ParseError:
                continue
    return slides


def _slide_sim(a_item: AlignItem, b_item: AlignItem, dice: Dice) -> float:
    a: _Slide = a_item.ref
    b: _Slide = b_item.ref
    if a.title and b.title:
        ts = dice(norm(a.title), norm(b.title))
    elif a.title or b.title:
        ts = 0.0
    else:
        ts = 1.0
    if a.body_text and b.body_text:
        bs = dice(a.body_text, b.body_text)
    elif a.body_text or b.body_text:
        bs = 0.0
    else:
        bs = 1.0
    return 0.45 * ts + 0.55 * bs


def _slide_name(num: int, title: str) -> str:
    t = (title or "").strip()
    if len(t) > 40:
        t = t[:40] + "…"
    return f"幻灯片 {num} · {t}" if t else f"幻灯片 {num}"


def diff_pptx(old, new, *, old_name: str | None = None,
              new_name: str | None = None) -> Report:
    old_slides = extract_slides(old)
    new_slides = extract_slides(new)
    dice = Dice()
    old_items = [AlignItem(s.key(), s.title + "\n" + s.body_text, "slide", ref=s)
                 for s in old_slides]
    new_items = [AlignItem(s.key(), s.title + "\n" + s.body_text, "slide", ref=s)
                 for s in new_slides]
    ops = align(old_items, new_items, threshold=0.35,
                sim=lambda a, b: _slide_sim(a, b, dice))
    sections: list[Section] = []
    stats = Stats()
    for op in ops:
        if op.kind == "delete":
            s = old_slides[op.old]
            blocks, bstats = whole_blocks(s.blocks, "delete")
            if not s.blocks:
                bstats.add("delete")
            stats.merge(bstats)
            sections.append(Section("slide", _slide_name(op.old + 1, s.title),
                                    "removed", blocks=blocks))
        elif op.kind == "insert":
            s = new_slides[op.new]
            blocks, bstats = whole_blocks(s.blocks, "insert")
            if not s.blocks:
                bstats.add("insert")
            stats.merge(bstats)
            sections.append(Section("slide", _slide_name(op.new + 1, s.title),
                                    "added", blocks=blocks))
        else:
            o, w = old_slides[op.old], new_slides[op.new]
            bds, bstats = diff_blocks(o.blocks, w.blocks)
            stats.merge(bstats)
            status = "changed" if any(bd.kind != "equal" for bd in bds) else "unchanged"
            sections.append(Section("slide", _slide_name(op.new + 1, w.title or o.title),
                                    status, blocks=bds))
    return Report("pptx", src_label(old), src_label(new),
                  old_name or src_name(old, "old.pptx"),
                  new_name or src_name(new, "new.pptx"), sections, stats)
