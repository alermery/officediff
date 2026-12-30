"""Self-contained, streaming side-by-side HTML report renderer.

Every row is produced as its own chunk so large reports (tens of thousands
of rows) never materialize as one giant string in memory.
"""
from __future__ import annotations

from datetime import datetime
from html import escape
from typing import Iterable, Iterator

from .models import Block, BlockDiff, InlineSeg, Report, Section, Stats, TableDiff

__all__ = ["render_html", "write_html", "iter_html"]

_STATUS_CN = {"changed": "有修改", "added": "新增", "removed": "删除", "unchanged": "无变化"}
_KIND_CN = {"docx": "正文", "pptx": "幻灯片", "xlsx": "工作表"}


def _e(text: str) -> str:
    return escape(text or "", quote=True).replace("\n", "<br>")


def _inline_side(segs: Iterable[InlineSeg], side: str) -> str:
    out: list[str] = []
    for s in segs:
        if s.kind == "equal":
            out.append(_e(s.text))
        elif side == "old" and s.kind == "delete":
            out.append("<del>" + _e(s.text) + "</del>")
        elif side == "new" and s.kind == "insert":
            out.append("<ins>" + _e(s.text) + "</ins>")
    return "".join(out)


def _col_letter(idx: int) -> str:
    s = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        s = chr(65 + rem) + s
    return s


def _para_html(block: Block, inner: str) -> str:
    classes = ["blk"]
    if block.style == "title":
        classes.append("title")
    elif block.level:
        classes.append(f"h{min(block.level, 6)}")
    bullet = bool(block.indent or block.meta.get("bullet"))
    if bullet:
        classes.append("ind")
    style = f' style="padding-left:{min(block.indent, 6) * 1.35:.2f}em"' if block.indent else ""
    bu = '<span class="bu">•</span>' if bullet else ""
    return f'<p class="{" ".join(classes)}"{style}>{bu}{inner}</p>'


def _table_ncols(td: TableDiff) -> int:
    n = 1
    for rd in td.rows:
        if rd.old:
            n = max(n, len(rd.old))
        if rd.new:
            n = max(n, len(rd.new))
    return n


def _table_side_chunks(td: TableDiff, side: str,
                       include_unchanged: bool = True) -> Iterator[str]:
    if td.kind == "insert" and side == "old":
        yield '<div class="tph">旧版本没有这部分内容</div>'
        return
    if td.kind == "delete" and side == "new":
        yield '<div class="tph">新版本已删除这部分内容</div>'
        return
    ncols = _table_ncols(td)
    gutter = td.row_numbers
    span = ncols + (1 if gutter else 0)
    yield '<table class="tbl">'
    if gutter:
        ths = "".join(f"<th>{_col_letter(k + 1)}</th>" for k in range(ncols))
        yield f'<thead><tr class="thead"><th class="tno"></th>{ths}</tr></thead>'
    yield "<tbody>"
    for idx, rd in enumerate(td.rows):
        if rd.kind == "equal" and not include_unchanged:
            continue
        row = rd.old if side == "old" else rd.new
        if row is None:
            label = "新增行" if side == "old" else "删除行"
            yield f'<tr class="trow gap"><td class="gap" colspan="{span}">{label}</td></tr>'
            continue
        keep = " keep" if idx == 0 else ""
        parts = [f'<tr class="trow {rd.kind}{keep}">']
        if gutter:
            no = rd.old_no if side == "old" else rd.new_no
            parts.append(f'<td class="tno">{"" if no is None else no}</td>')
        if rd.kind == "equal" or not rd.cells:
            for k in range(ncols):
                val = row[k] if k < len(row) else ""
                cls = "tc c-eq" + (" c-empty" if val == "" else "")
                parts.append(f'<td class="{cls}">{_e(val)}</td>')
        else:
            cds = rd.cells
            for k in range(ncols):
                cd = cds[k] if k < len(cds) else None
                if cd is None:
                    parts.append('<td class="tc c-empty"></td>')
                elif cd.kind == "equal":
                    val = row[k] if k < len(row) else ""
                    parts.append(f'<td class="tc c-eq">{_e(val)}</td>')
                elif cd.kind == "replace":
                    if cd.inline:
                        inner = _inline_side(cd.inline, side)
                    else:
                        inner = _e((cd.old if side == "old" else cd.new) or "")
                    parts.append(f'<td class="tc c-chg">{inner}</td>')
                elif cd.kind == "insert":
                    if side == "new":
                        parts.append(f'<td class="tc c-ins">{_e(cd.new or "")}</td>')
                    else:
                        parts.append('<td class="tc c-empty"></td>')
                else:  # delete
                    if side == "old":
                        parts.append(f'<td class="tc c-del">{_e(cd.old or "")}</td>')
                    else:
                        parts.append('<td class="tc c-empty"></td>')
        parts.append("</tr>")
        yield "".join(parts)
    yield "</tbody></table>"


def _block_row_chunks(bd: BlockDiff, include_unchanged: bool = True) -> Iterator[str]:
    kind = bd.kind
    if bd.table is not None:
        left_cls = "cell old tblcell" + (" empty" if kind == "insert" else "")
        right_cls = "cell new tblcell" + (" empty" if kind == "delete" else "")
        yield f'<div class="row r-{kind}"><div class="{left_cls}">'
        if kind == "insert":
            yield '<div class="ph">—</div>'
        else:
            yield from _table_side_chunks(bd.table, "old", include_unchanged)
        yield f'</div><div class="{right_cls}">'
        if kind == "delete":
            yield '<div class="ph">—</div>'
        else:
            yield from _table_side_chunks(bd.table, "new", include_unchanged)
        yield "</div></div>\n"
        return
    old_inner = ""
    new_inner = ""
    note = ""
    if kind == "equal":
        old_inner = _para_html(bd.old, _e(bd.old.text))
        new_inner = _para_html(bd.new, _e(bd.new.text))
    elif kind == "delete":
        old_inner = _para_html(bd.old, _e(bd.old.text))
    elif kind == "insert":
        new_inner = _para_html(bd.new, _e(bd.new.text))
    else:
        segs = bd.inline
        old_txt = _inline_side(segs, "old") if segs else _e(bd.old.text)
        new_txt = _inline_side(segs, "new") if segs else _e(bd.new.text)
        old_inner = _para_html(bd.old, old_txt)
        new_inner = _para_html(bd.new, new_txt)
        if bd.style_change:
            note = f'<div class="note">样式变更：{_e(bd.style_change)}</div>'
    left_cls = "cell old" + (" empty" if kind == "insert" else "")
    right_cls = "cell new" + (" empty" if kind == "delete" else "")
    mk_old = "" if kind in ("equal", "insert") else '<span class="mk">−</span>'
    mk_new = "" if kind in ("equal", "delete") else '<span class="mk">+</span>'
    left = old_inner if old_inner else '<div class="ph">—</div>'
    right = (new_inner + note) if new_inner else '<div class="ph">—</div>'
    yield (f'<div class="row r-{kind}"><div class="{left_cls}">{mk_old}{left}</div>'
           f'<div class="{right_cls}">{mk_new}{right}</div></div>\n')


def _section_stats(sec: Section) -> Stats:
    st = Stats()
    if sec.table is not None:
        for rd in sec.table.rows:
            st.add(rd.kind)
        return st
    for bd in sec.blocks:
        if bd.table is not None:
            for rd in bd.table.rows:
                st.add(rd.kind)
        else:
            st.add(bd.kind)
    return st


def _section_chunks(sec: Section, idx: int, include_unchanged: bool) -> Iterator[str]:
    st = _section_stats(sec)
    parts: list[str] = []
    if st.changed:
        parts.append(f"修改 {st.changed}")
    if st.added:
        parts.append(f"新增 {st.added}")
    if st.removed:
        parts.append(f"删除 {st.removed}")
    if not parts:
        parts.append("无差异")
    elif st.unchanged:
        parts.append(f"未变 {st.unchanged}")
    note = " · ".join(parts)
    yield (f'<section class="sec {sec.status}" id="sec-{idx}"><header class="sec-head">'
           f"<h2>{_e(sec.name)}</h2>"
           f'<span class="chip st-{sec.status}">{_STATUS_CN[sec.status]}</span>'
           f'<span class="sec-note">{note}</span></header><div class="rows">')
    if sec.table is not None:
        td = sec.table
        yield f'<div class="row r-{td.kind}"><div class="cell old tblcell">'
        yield from _table_side_chunks(td, "old", include_unchanged)
        yield '</div><div class="cell new tblcell">'
        yield from _table_side_chunks(td, "new", include_unchanged)
        yield '</div></div>\n'
    else:
        for bd in sec.blocks:
            if bd.kind == "equal" and not include_unchanged:
                continue
            yield from _block_row_chunks(bd, include_unchanged)
    yield "</div></section>\n"


def _verdict(report: Report, has_changes: bool) -> str:
    if not has_changes:
        return "两份文件内容一致，没有差异"
    cnt = {"changed": 0, "added": 0, "removed": 0}
    for sec in report.sections:
        if sec.status in cnt:
            cnt[sec.status] += 1
    parts: list[str] = []
    if cnt["changed"]:
        parts.append(f"修改 {cnt['changed']}")
    if cnt["added"]:
        parts.append(f"新增 {cnt['added']}")
    if cnt["removed"]:
        parts.append(f"删除 {cnt['removed']}")
    return f"{_KIND_CN.get(report.kind, '内容')}：{' · '.join(parts)}"


def _chunks(report: Report, include_unchanged: bool) -> Iterator[str]:
    s = report.stats
    has_changes = s.diff_count > 0
    sections = [sec for sec in report.sections
                if include_unchanged or sec.status != "unchanged"]
    body_cls = ' class="only-changes"' if (has_changes and include_unchanged) else ""
    title = f"officediff · {report.old_name} → {report.new_name}"
    yield (
        '<!doctype html>\n<html lang="zh-CN">\n<head>\n<meta charset="utf-8">\n'
        '<meta name="viewport" content="width=device-width, initial-scale=1">\n'
        f"<title>{_e(title)}</title>\n<style>{_CSS}</style>\n</head>\n<body{body_cls}>\n"
    )
    yield (
        '<header class="topbar"><div class="wrap bar">'
        '<div class="brand"><span class="logo">⇄</span><span>officediff</span>'
        f'<span class="kind">{report.kind.upper()}</span></div>'
        f'<div class="files"><span class="file" title="旧版本"><b>旧</b>{_e(report.old_name)}</span>'
        '<span class="arrow">→</span>'
        f'<span class="file" title="新版本"><b class="n">新</b>{_e(report.new_name)}</span></div>'
        '</div></header>\n<main class="wrap">\n'
    )
    yield (
        '<section class="summary">'
        f'<div class="stat m"><b>{s.changed}</b><span>修改</span></div>'
        f'<div class="stat a"><b>{s.added}</b><span>新增</span></div>'
        f'<div class="stat d"><b>{s.removed}</b><span>删除</span></div>'
        f'<div class="stat s"><b>{s.unchanged}</b><span>未变</span></div>'
        f'<div class="verdict">{_e(_verdict(report, has_changes))}</div>'
        '</section>\n'
    )
    if not has_changes:
        yield '<div class="identical"><b>✓ 一致</b>两份文件的内容完全一致，没有差异。</div>\n'
    legend = ('<span class="legend"><span class="lg del"><i></i>删除 / 旧</span>'
              '<span class="lg ins"><i></i>新增 / 新</span></span>')
    if include_unchanged:
        checked = " checked" if has_changes else ""
        yield (
            '<div class="toolbar">'
            f'<label class="switch"><input type="checkbox" id="only-changes"{checked}><span>仅显示差异</span></label>'
            '<span class="hint">取消勾选可查看全部内容</span>'
            f'{legend}</div>\n'
        )
    else:
        yield ('<div class="toolbar"><span class="hint">仅包含差异内容（未包含未变更部分）</span>'
               f'{legend}</div>\n')
    if len(sections) > 1:
        links = "".join(
            f'<a href="#sec-{i}" class="{sec.status}">{_e(sec.name)}</a>'
            for i, sec in enumerate(sections)
        )
        yield f'<nav class="toc">{links}</nav>\n'
    for i, sec in enumerate(sections):
        yield from _section_chunks(sec, i, include_unchanged)
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    yield (
        f'\n<footer class="foot">officediff · 生成于 {now} · 单文件离线报告，可直接分享或用浏览器打印</footer>\n'
        f'</main>\n<script>{_JS}</script>\n</body>\n</html>\n'
    )


def iter_html(report: Report, *, include_unchanged: bool = True) -> Iterator[str]:
    """Yield the report HTML chunk by chunk (used to stream reports over HTTP)."""
    return _chunks(report, include_unchanged)


def render_html(report: Report, *, include_unchanged: bool = True) -> str:
    return "".join(_chunks(report, include_unchanged))


def write_html(report: Report, path, *, include_unchanged: bool = True) -> None:
    with open(path, "w", encoding="utf-8") as fp:
        fp.writelines(_chunks(report, include_unchanged))


_JS = """(function () {
  var cb = document.getElementById('only-changes');
  if (!cb) return;
  function apply() { document.body.classList.toggle('only-changes', cb.checked); }
  cb.addEventListener('change', apply);
  apply();
})();"""

_CSS = """\
:root{--bg:#fff;--panel:#f6f8fa;--panel2:#fbfcfd;--border:#d8dee4;--border-soft:#eaeef2;--text:#1f2328;--muted:#656d76;--faint:#8c959f;--add-bg:#e6ffec;--add-strong:#b7f0c5;--add-mark:#116329;--del-bg:#ffebe9;--del-strong:#ffc9c5;--del-mark:#a40e26;--accent:#0969da;--radius:10px;--mono:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;--sans:-apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Hiragino Sans GB","Microsoft YaHei","Noto Sans CJK SC","Source Han Sans SC",sans-serif}
*{box-sizing:border-box}
html{scroll-behavior:smooth;scroll-padding-top:84px}
body{margin:0;background:var(--bg);color:var(--text);font-family:var(--sans);font-size:15px;line-height:1.65;-webkit-font-smoothing:antialiased}
.wrap{max-width:1280px;margin:0 auto;padding:0 24px}
.topbar{position:sticky;top:0;z-index:20;background:rgba(255,255,255,.93);backdrop-filter:blur(8px);border-bottom:1px solid var(--border)}
.topbar .bar{display:flex;align-items:center;gap:16px;height:54px}
.brand{display:flex;align-items:center;gap:8px;font-weight:700;font-size:16px;white-space:nowrap}
.logo{display:inline-grid;place-items:center;width:26px;height:26px;border-radius:7px;background:linear-gradient(135deg,#0969da,#1a7f37);color:#fff;font-size:14px}
.kind{font-size:11px;font-weight:700;letter-spacing:.06em;color:var(--muted);background:var(--panel);border:1px solid var(--border);border-radius:5px;padding:1px 6px}
.files{display:flex;align-items:center;gap:8px;min-width:0;margin-left:auto;color:var(--muted);font-size:13px}
.file{display:inline-flex;align-items:center;gap:6px;max-width:38vw;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;padding:3px 9px;border:1px solid var(--border);border-radius:7px;background:var(--panel);color:var(--text)}
.file b{font-size:11px;font-weight:700;padding:0 4px;border-radius:4px;color:#fff;background:#8c959f}
.file b.n{background:#1a7f37}
.arrow{color:var(--faint)}
.summary{display:flex;flex-wrap:wrap;gap:10px;align-items:stretch;margin:20px 0 4px}
.stat{display:flex;flex-direction:column;min-width:86px;padding:9px 16px;border:1px solid var(--border);border-radius:var(--radius);background:var(--panel2)}
.stat b{font-size:22px;line-height:1.15;font-weight:700;font-variant-numeric:tabular-nums}
.stat span{font-size:12px;color:var(--muted)}
.stat.m b{color:#9a6700}.stat.a b{color:#1a7f37}.stat.d b{color:#cf222e}.stat.s b{color:var(--faint)}
.verdict{display:flex;align-items:center;margin-left:auto;padding:0 6px;font-size:13.5px;color:var(--muted)}
.identical{margin:16px 0;padding:14px 18px;border:1px solid #b7f0c5;background:#f0fff4;border-radius:var(--radius);color:#116329;font-size:14px}
.identical b{margin-right:8px}
.toolbar{display:flex;align-items:center;gap:14px;padding:12px 4px;border-bottom:1px solid var(--border-soft);font-size:13px;color:var(--muted)}
.toolbar .switch{display:inline-flex;align-items:center;gap:8px;cursor:pointer;user-select:none;color:var(--text);font-weight:600;font-size:13.5px}
.toolbar input{width:16px;height:16px;accent-color:#0969da;cursor:pointer}
.toolbar .hint{color:var(--faint)}
.toolbar .legend{margin-left:auto;display:flex;gap:10px;align-items:center}
.lg{display:inline-flex;align-items:center;gap:5px;font-size:12px}
.lg i{display:inline-block;width:12px;height:12px;border-radius:3px}
.lg.del i{background:var(--del-strong)}
.lg.ins i{background:var(--add-strong)}
.toc{display:flex;flex-wrap:wrap;gap:6px;padding:12px 0 0}
.toc a{font-size:12.5px;color:var(--muted);text-decoration:none;padding:2px 10px;border:1px solid var(--border);border-radius:999px;background:#fff}
.toc a:hover{color:var(--accent);border-color:var(--accent)}
.toc a.added{color:var(--add-mark);border-color:var(--add-strong)}
.toc a.removed{color:var(--del-mark);border-color:var(--del-strong)}
.sec{margin:20px 0 6px;border:1px solid var(--border);border-radius:var(--radius);overflow:hidden;background:#fff}
.sec-head{display:flex;align-items:center;gap:10px;flex-wrap:wrap;padding:9px 16px;background:var(--panel);border-bottom:1px solid var(--border)}
.sec-head h2{margin:0;font-size:14px;font-weight:700}
.chip{font-size:11.5px;font-weight:700;padding:2px 9px;border-radius:999px;white-space:nowrap}
.st-changed{background:#fff8c5;color:#9a6700}
.st-added{background:#dafbe1;color:#116329}
.st-removed{background:#ffebe9;color:#a40e26}
.st-unchanged{background:#eaeef2;color:#57606a}
.sec-note{font-size:12px;color:var(--muted);margin-left:auto}
.rows{display:flex;flex-direction:column}
.row{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);border-bottom:1px solid var(--border-soft)}
.row:last-child{border-bottom:none}
.cell{position:relative;min-width:0;padding:10px 14px 10px 30px;overflow-wrap:anywhere}
.cell.tblcell{padding:8px 10px}
.cell.old{border-right:1px solid var(--border-soft)}
.mk{position:absolute;left:10px;top:10px;font-family:var(--mono);font-weight:700;font-size:13px;color:var(--faint);user-select:none}
.row.r-delete .cell.old{background:var(--del-bg)}
.row.r-delete .cell.old .mk{color:var(--del-mark)}
.row.r-insert .cell.new{background:var(--add-bg)}
.row.r-insert .cell.new .mk{color:var(--add-mark)}
.row.r-replace .cell.old{background:#fffbfb}
.row.r-replace .cell.new{background:#f8fdfa}
.cell.empty{display:flex;align-items:center;justify-content:center;background:#fafbfc}
.ph{color:var(--faint)}
.tph{padding:18px;text-align:center;color:var(--faint);border:1px dashed var(--border);border-radius:8px;font-size:13px}
.blk{margin:0;font-size:14.5px;line-height:1.75;word-break:break-word}
.blk+.blk{margin-top:6px}
.blk.h1{font-size:19px;font-weight:700;line-height:1.5}
.blk.h2{font-size:17px;font-weight:700;line-height:1.5}
.blk.h3{font-size:15.5px;font-weight:700}
.blk.h4,.blk.h5,.blk.h6{font-size:14.5px;font-weight:700}
.blk.title{font-size:19px;font-weight:700;line-height:1.45}
.blk.ind .bu{display:inline-block;width:1.15em;color:var(--faint)}
del{background:var(--del-strong);color:#5c0b16;text-decoration:none;border-radius:3px;padding:0 2px}
ins{background:var(--add-strong);color:#0a3622;text-decoration:none;border-radius:3px;padding:0 2px}
.note{margin-top:6px;font-size:12px;color:#9a6700;background:#fff8c5;border-radius:5px;padding:2px 8px;display:inline-block}
.tbl{width:100%;border-collapse:collapse;font-size:13px;table-layout:fixed}
.tbl .thead th{background:var(--panel);border:1px solid var(--border);padding:3px 6px;font-weight:600;font-size:11.5px;color:var(--muted);text-align:center}
.tbl td{border:1px solid var(--border);padding:4px 8px;vertical-align:top;overflow-wrap:anywhere}
.tbl .tno{width:2.8em;text-align:right;color:var(--faint);font-family:var(--mono);font-size:11.5px;background:var(--panel2)}
.tc{min-width:0}
.c-empty{background:#fafbfc}
.cell.old .trow.delete td{background:var(--del-bg)}
.cell.new .trow.insert td{background:var(--add-bg)}
.cell.old .trow.replace td.c-chg{background:#ffdfdc}
.cell.new .trow.replace td.c-chg{background:#ccf3d8}
.trow.gap td.gap{background:repeating-linear-gradient(45deg,#f6f8fa,#f6f8fa 6px,#eef1f4 6px,#eef1f4 12px);color:var(--faint);font-size:12px;text-align:center;padding:7px}
.foot{margin:30px 0 36px;color:var(--faint);font-size:12px;text-align:center}
body.only-changes .row.r-equal{display:none}
body.only-changes .sec.unchanged{display:none}
body.only-changes .trow.equal:not(.keep){display:none}
body.only-changes .toc a.unchanged{display:none}
@media (max-width:900px){
  .row{grid-template-columns:1fr}
  .cell.old{border-right:none;border-bottom:1px solid var(--border-soft)}
  .files{display:none}
  .verdict{margin-left:0;width:100%}
}
@media print{.topbar{position:static}.toolbar{display:none}}
"""
