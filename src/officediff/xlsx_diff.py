"""XLSX extraction (stdlib streaming XML, no openpyxl) + per-sheet diff.

Reads workbook.xml for sheet order, sharedStrings.xml for strings,
styles.xml for date formats and streams each worksheet row by row so that
peak memory stays proportional to one row plus the shared string table.
"""
from __future__ import annotations

import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from typing import Optional

from .diffcore import src_label, src_name
from .models import Report, Section, Stats
from .tables import diff_rows, rows_only_table

__all__ = ["extract_sheets", "diff_xlsx"]

_X = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_XR = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_XC = _X + "c"
_XV = _X + "v"
_XT = _X + "t"
_XIS = _X + "is"
_XROW = _X + "row"
_XSHEETDATA = _X + "sheetData"
_XR_TAG = _X + "r"
_XSI = _X + "si"

_DATE_FMT_IDS = frozenset(
    [14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
     45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58]
)
_BRACKET_RE = re.compile(r"\[([^\]]*)\]")
_DATE_CODE_RE = re.compile(r"[ydhs]", re.IGNORECASE)


def _is_date_code(code: str) -> bool:
    def _fix(m):
        inner = m.group(1).strip().lower()
        return "h" if inner and set(inner) <= set("hms") else ""

    c = _BRACKET_RE.sub(_fix, code or "")
    c = re.sub(r'"[^"]*"|\\.|_.|\*.', "", c)
    return bool(_DATE_CODE_RE.search(c))


def _load_workbook_info(zf: zipfile.ZipFile):
    """Return ([(sheet name, zip member)], date1904)."""
    try:
        root = ET.fromstring(zf.read("xl/workbook.xml"))
    except (KeyError, ET.ParseError):
        return [], False
    date1904 = False
    wpr = root.find(_X + "workbookPr")
    if wpr is not None and (wpr.get("date1904") or "").lower() in ("1", "true"):
        date1904 = True
    rels: dict[str, str] = {}
    try:
        rroot = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        for rel in rroot:
            rid = rel.get("Id")
            target = rel.get("Target")
            if rid and target:
                rels[rid] = target
    except (KeyError, ET.ParseError):
        pass
    out: list[tuple[str, str]] = []
    sheets = root.find(_X + "sheets")
    if sheets is not None:
        for sh in sheets.findall(_X + "sheet"):
            name = sh.get("name") or ""
            target = rels.get(sh.get(_XR + "id") or "", "")
            if not target:
                continue
            if target.startswith("/"):
                member = target.lstrip("/")
            else:
                member = posixpath.normpath(posixpath.join("xl", target))
            out.append((name, member))
    if not out:
        files = [n for n in zf.namelist()
                 if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")]
        files.sort(key=lambda n: int("".join(ch for ch in n.rsplit("/", 1)[-1] if ch.isdigit()) or 0))
        out = [(f"Sheet{i + 1}", n) for i, n in enumerate(files)]
    return out, date1904


def _shared_strings(zf: zipfile.ZipFile) -> list[str]:
    try:
        fp = zf.open("xl/sharedStrings.xml")
    except KeyError:
        return []
    out: list[str] = []
    with fp:
        for _, elem in ET.iterparse(fp, events=("end",)):
            if elem.tag != _XSI:
                continue
            parts: list[str] = []
            for child in elem:
                if child.tag == _XT:
                    parts.append(child.text or "")
                elif child.tag == _XR_TAG:
                    for t in child.findall(_XT):
                        parts.append(t.text or "")
            out.append("".join(parts))
            elem.clear()
    return out


def _load_date_styles(zf: zipfile.ZipFile) -> set[int]:
    """Style indexes whose number format renders a date or time."""
    try:
        root = ET.fromstring(zf.read("xl/styles.xml"))
    except (KeyError, ET.ParseError):
        return set()
    custom: dict[int, str] = {}
    nfs = root.find(_X + "numFmts")
    if nfs is not None:
        for nf in nfs.findall(_X + "numFmt"):
            fid = nf.get("numFmtId") or ""
            if fid.isdigit():
                custom[int(fid)] = nf.get("formatCode") or ""
    out: set[int] = set()
    cxfs = root.find(_X + "cellXfs")
    if cxfs is None:
        return out
    for idx, xf in enumerate(cxfs.findall(_X + "xf")):
        fid_s = xf.get("numFmtId") or "0"
        if not fid_s.isdigit():
            continue
        fid = int(fid_s)
        code = custom.get(fid)
        if code is not None:
            if _is_date_code(code):
                out.add(idx)
        elif fid in _DATE_FMT_IDS:
            out.add(idx)
    return out


_COL_CACHE: dict[str, int] = {}


def _col_of(ref: str) -> int:
    """0-based column index of a cell reference such as "BC12" (-1 if no letters)."""
    letters = ref.rstrip("0123456789")
    if not letters:
        return -1
    col = _COL_CACHE.get(letters)
    if col is None:
        n = 0
        for ch in letters:
            n = n * 26 + (ord(ch.upper()) - 64)
        col = n - 1
        if len(_COL_CACHE) < 4096:
            _COL_CACHE[letters] = col
    return col


def _num_text(s: str) -> str:
    if "." not in s and "e" not in s and "E" not in s:
        return s
    try:
        f = float(s)
    except ValueError:
        return s
    if f.is_integer() and abs(f) < 1e15:
        return str(int(f))
    return str(f)


def _serial_to_text(serial: float, date1904: bool) -> str:
    if serial < 0:
        return str(serial)
    try:
        if date1904:
            dt = datetime(1904, 1, 1) + timedelta(days=serial)
        else:
            base = datetime(1899, 12, 31) if serial < 60 else datetime(1899, 12, 30)
            dt = base + timedelta(days=serial)
    except (OverflowError, ValueError, OSError):
        return str(serial)
    if dt.microsecond >= 500_000:
        dt = (dt + timedelta(seconds=1)).replace(microsecond=0)
    else:
        dt = dt.replace(microsecond=0)
    if serial < 1:
        return dt.strftime("%H:%M:%S")
    if serial == int(serial):
        return dt.strftime("%Y-%m-%d")
    return dt.strftime("%Y-%m-%d %H:%M:%S")


def _cell_text(c, shared: list[str], date_styles: set[int], date1904: bool) -> str:
    t = c.get("t") or "n"
    if t == "inlineStr":
        is_el = c.find(_XIS)
        if is_el is None:
            return ""
        return "".join(el.text or "" for el in is_el.iter(_XT))
    v = c.find(_XV)
    if v is None or v.text is None:
        return ""
    raw = v.text
    if t == "s":
        try:
            idx = int(raw)
        except ValueError:
            return ""
        return shared[idx] if 0 <= idx < len(shared) else ""
    if t == "str":
        return raw
    if t == "b":
        return "TRUE" if raw.strip() in ("1", "TRUE", "true") else "FALSE"
    if t == "e":
        return raw
    s = raw.strip()
    if not s:
        return ""
    style = c.get("s") or ""
    if style.isdigit() and int(style) in date_styles:
        try:
            return _serial_to_text(float(s), date1904)
        except ValueError:
            return s
    return _num_text(s)


def _row_cells(row, shared: list[str], date_styles: set[int], date1904: bool) -> list[str]:
    cells: list[str] = []
    for c in row:
        if c.tag != _XC:
            continue
        ref = c.get("r")
        col = _col_of(ref) if ref else -1
        val = _cell_text(c, shared, date_styles, date1904)
        if col < 0 or col >= len(cells):
            if col > len(cells):
                cells.extend([""] * (col - len(cells)))
            cells.append(val)
        else:
            cells[col] = val
    while cells and cells[-1] == "":
        cells.pop()
    return cells


def _read_sheet(zf: zipfile.ZipFile, member: str, shared: list[str],
                date_styles: set[int], date1904: bool) -> list[tuple[int, list[str]]]:
    rows: list[tuple[int, list[str]]] = []
    last_row = 0
    with zf.open(member) as fp:
        for _, elem in ET.iterparse(fp, events=("end",)):
            if elem.tag != _XROW:
                continue
            r_attr = elem.get("r") or ""
            row_no = int(r_attr) if r_attr.isdigit() else last_row + 1
            last_row = row_no
            cells = _row_cells(elem, shared, date_styles, date1904)
            if cells:
                rows.append((row_no, cells))
            elem.clear()
    return rows


def extract_sheets(path) -> dict[str, list[tuple[int, list[str]]]]:
    """Stream a workbook and return sheet name -> [(1-based row number, cell texts)]."""
    try:
        zf = zipfile.ZipFile(path)
    except zipfile.BadZipFile as exc:
        raise ValueError(f"不是有效的 xlsx 文件（{src_label(path)}）") from exc
    with zf:
        infos, date1904 = _load_workbook_info(zf)
        if not infos:
            raise ValueError(f"不是有效的 xlsx 文件（{src_label(path)}）：缺少 xl/workbook.xml")
        shared = _shared_strings(zf)
        date_styles = _load_date_styles(zf)
        sheets: dict[str, list[tuple[int, list[str]]]] = {}
        for name, member in infos:
            try:
                sheets[name] = _read_sheet(zf, member, shared, date_styles, date1904)
            except KeyError:
                continue
        return sheets


def diff_xlsx(old, new, *, old_name: str | None = None,
              new_name: str | None = None) -> Report:
    old_sheets = extract_sheets(old)
    new_sheets = extract_sheets(new)
    order = list(new_sheets) + [name for name in old_sheets if name not in new_sheets]
    sections: list[Section] = []
    stats = Stats()
    for name in order:
        o: Optional[list[tuple[int, list[str]]]] = old_sheets.get(name)
        n: Optional[list[tuple[int, list[str]]]] = new_sheets.get(name)
        if o is not None and n is not None:
            td = diff_rows([r for _, r in o], [r for _, r in n],
                           old_nos=[i for i, _ in o], new_nos=[i for i, _ in n],
                           row_numbers=True)
            status = "changed" if any(rd.kind != "equal" for rd in td.rows) else "unchanged"
            sections.append(Section("sheet", f"工作表 · {name}", status, table=td))
            for rd in td.rows:
                stats.add(rd.kind)
        elif n is not None:
            rows = [r for _, r in n]
            nos = [i for i, _ in n]
            td = rows_only_table(rows, kind="insert", nos=nos, row_numbers=True)
            sections.append(Section("sheet", f"工作表 · {name}", "added", table=td))
            stats.add("insert", max(len(rows), 1))
        else:
            rows = [r for _, r in o]  # type: ignore[union-attr]
            nos = [i for i, _ in o]   # type: ignore[union-attr]
            td = rows_only_table(rows, kind="delete", nos=nos, row_numbers=True)
            sections.append(Section("sheet", f"工作表 · {name}", "removed", table=td))
            stats.add("delete", max(len(rows), 1))
    return Report("xlsx", src_label(old), src_label(new),
                  old_name or src_name(old, "old.xlsx"),
                  new_name or src_name(new, "new.xlsx"), sections, stats)
