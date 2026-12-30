"""Performance benchmark for officediff.

Generates large synthetic docx / pptx / xlsx pairs and measures, in a fresh
subprocess per format, the diff time, report writing time and peak memory.

Usage:
    python scripts/benchmark.py            # generate fixtures + measure
    python scripts/benchmark.py --skip-gen # reuse fixtures in bench/_tmp
    python scripts/benchmark.py --only docx

Requires the dev extras (python-docx, python-pptx, openpyxl).
"""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
_TMP = ROOT / "bench" / "_tmp"


def gen_docx(n_para: int = 3000, n_tables: int = 30):
    from docx import Document

    def build(path: Path, v2: bool) -> None:
        doc = Document()
        for i in range(n_para):
            text = (f"第 {i} 段：本季度业务回顾条目 {i}，用于验证大型文档的对齐与差异计算性能，"
                    f"包含营收、毛利与客户等描述。")
            if v2 and i % 15 == 0:
                text = text.replace("营收", "营收与利润")
            if v2 and 500 <= i < 520:
                continue                                  # 删除 20 段
            doc.add_paragraph(text)
            if v2 and i == 1200:
                for k in range(20):                       # 插入 20 段
                    doc.add_paragraph(f"第 1200-{k} 段：Q4 新增计划条目 {k}，用于测试插入段的定位与对齐。")
            if i % (n_para // n_tables) == 0:
                rows = [[f"指标 {r}", str(1000 + i + r), f"{r * 1.5:.1f}%"] for r in range(8)]
                if v2:
                    rows[3][1] = str(2000 + i)
                t = doc.add_table(rows=len(rows), cols=3)
                for ri, row in enumerate(rows):
                    for ci, val in enumerate(row):
                        t.cell(ri, ci).text = val
        doc.save(str(path))

    old, new = _TMP / "big_v1.docx", _TMP / "big_v2.docx"
    build(old, False)
    build(new, True)
    return old, new


def gen_pptx(n_slides: int = 120):
    from pptx import Presentation

    def build(path: Path, v2: bool) -> None:
        prs = Presentation()
        layout = prs.slide_layouts[1]
        for i in range(n_slides):
            if v2 and i == 60:
                continue
            s = prs.slides.add_slide(layout)
            s.shapes.title.text = f"第 {i} 页 · 业务回顾"
            tf = s.placeholders[1].text_frame
            tf.text = f"要点 1：营收 {1000 + i} 万元，同比增长 {i % 30}%"
            for k in range(2, 7):
                p = tf.add_paragraph()
                p.text = f"要点 {k}：本页第 {k} 条说明，用于测试幻灯片文本差异"
                p.level = 0
            if v2 and i % 10 == 0:
                tf.paragraphs[1].text = tf.paragraphs[1].text + "（已更新）"
        if v2:
            s = prs.slides.add_slide(layout)
            s.shapes.title.text = "新增页"
            s.placeholders[1].text_frame.text = "新增内容"
        prs.save(str(path))

    old, new = _TMP / "big_v1.pptx", _TMP / "big_v2.pptx"
    build(old, False)
    build(new, True)
    return old, new


def gen_xlsx(n_rows: int = 20000):
    from openpyxl import Workbook

    def build(path: Path, v2: bool) -> None:
        wb = Workbook(write_only=True)
        ws = wb.create_sheet("数据")
        ws.append(["ID", "名称", "类别", "数量", "单价", "金额", "状态", "备注"])
        for i in range(n_rows):
            if v2 and 7000 <= i < 7010:
                continue
            qty = i % 100 + 1
            price = (i % 50) * 1.5 + 10
            if v2 and i % 200 == 0:
                qty += 5
            ws.append([i, f"条目 {i}", f"类别 {i % 12}", qty, price, qty * price,
                       "进行中" if i % 3 else "完成", f"备注 {i}"])
            if v2 and i == 12000:
                for k in range(10):
                    ws.append([500000 + k, f"新增条目 {k}", "类别 0", k + 1, 10,
                               (k + 1) * 10, "新增", "新"])
        wb.save(str(path))

    old, new = _TMP / "big_v1.xlsx", _TMP / "big_v2.xlsx"
    build(old, False)
    build(new, True)
    return old, new


def _worker(kind: str, a: str, b: str) -> None:
    import resource
    import tracemalloc

    from officediff import diff_files
    from officediff.render_html import write_html
    from officediff.render_text import render_text

    # pass 1: wall time + OS-level peak RSS (no tracemalloc overhead)
    out = _TMP / f"bench_{kind}.html"
    t0 = time.perf_counter()
    report = diff_files(a, b)
    t1 = time.perf_counter()
    write_html(report, out)
    t2 = time.perf_counter()
    txt = render_text(report)
    rss = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / 1024.0
    diff_s, html_s = t1 - t0, t2 - t1
    # pass 2: peak Python allocations for diff + HTML write
    tracemalloc.start()
    report = diff_files(a, b)
    write_html(report, out)
    _, peak = tracemalloc.get_traced_memory()
    tracemalloc.stop()
    print(json.dumps({
        "kind": kind, "diff_s": round(diff_s, 3), "html_s": round(html_s, 3),
        "html_mb": round(out.stat().st_size / 1e6, 2),
        "peak_traced_mb": round(peak / 1e6, 1), "max_rss_mb": round(rss, 1),
        "changes": report.stats.diff_count, "text_len": len(txt),
    }))


def _worker_baseline_docx(a: str, b: str) -> None:
    """Reference: python-docx loads the whole object model of both files."""
    import resource

    from docx import Document

    t0 = time.perf_counter()
    n = 0
    for p in (a, b):
        doc = Document(p)
        n += len(doc.paragraphs) + len(doc.tables)
    t1 = time.perf_counter()
    rss = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / 1024.0
    print(json.dumps({"load_s": round(t1 - t0, 3), "max_rss_mb": round(rss, 1), "blocks": n}))


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--worker", nargs=3, metavar=("KIND", "OLD", "NEW"))
    ap.add_argument("--baseline-docx", nargs=2, metavar=("OLD", "NEW"))
    ap.add_argument("--only", choices=["docx", "pptx", "xlsx"])
    ap.add_argument("--skip-gen", action="store_true")
    args = ap.parse_args()
    if args.worker:
        _worker(*args.worker)
        return
    if args.baseline_docx:
        _worker_baseline_docx(*args.baseline_docx)
        return

    _TMP.mkdir(parents=True, exist_ok=True)
    env = dict(os.environ, PYTHONPATH=str(ROOT / "src"))
    if args.skip_gen:
        pairs = {k: (_TMP / f"big_v1.{k}", _TMP / f"big_v2.{k}") for k in ("docx", "pptx", "xlsx")}
    else:
        print("generating fixtures ...")
        pairs = {"docx": gen_docx(), "pptx": gen_pptx(), "xlsx": gen_xlsx()}

    for kind, (a, b) in pairs.items():
        if args.only and kind != args.only:
            continue
        size = (a.stat().st_size + b.stat().st_size) / 1e6
        res = json.loads(subprocess.run(
            [sys.executable, __file__, "--worker", kind, str(a), str(b)],
            capture_output=True, text=True, env=env, check=True).stdout.strip().splitlines()[-1])
        print(f"{kind:5s} 输入 {size:6.1f} MB | diff {res['diff_s']:5.2f}s | html {res['html_s']:5.2f}s "
              f"({res['html_mb']} MB) | peak traced {res['peak_traced_mb']:5.1f} MB | "
              f"max RSS {res['max_rss_mb']:5.1f} MB | 差异 {res['changes']}")
        if kind == "docx":
            base = json.loads(subprocess.run(
                [sys.executable, __file__, "--baseline-docx", str(a), str(b)],
                capture_output=True, text=True, env=env, check=True).stdout.strip().splitlines()[-1])
            print(f"      [基线] python-docx 整包加载 {base['load_s']:.2f}s，max RSS {base['max_rss_mb']:.1f} MB")


if __name__ == "__main__":
    main()
