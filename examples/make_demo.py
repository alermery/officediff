"""Build the demo fixtures and regenerate examples/out/*.

Usage: python examples/make_demo.py
Requires: python-docx, python-pptx, openpyxl (dev extras).
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT.parent / "src"))

from officediff import diff_files, render_text, write_html  # noqa: E402


def build_docx_pairs(files: Path) -> None:
    from docx import Document

    def build(path: Path, v2: bool) -> None:
        doc = Document()
        doc.add_paragraph("2026 年 Q3 业务回顾", style="Title")
        doc.add_heading("一、整体表现", level=1)
        if v2:
            doc.add_paragraph("本季度公司实现营收 5,040 万元，同比增长 22%，环比增长 9%。核心业务线保持稳定，新客户签约数量达到 131 家。")
            doc.add_paragraph("毛利率方面，本季度为 63.4%，较上季度提升 2.6 个百分点，主要得益于供应链成本优化与产品结构调整。")
        else:
            doc.add_paragraph("本季度公司实现营收 4,820 万元，同比增长 18%，环比增长 6%。核心业务线保持稳定，新客户签约数量达到 126 家。")
            doc.add_paragraph("毛利率方面，本季度为 61.2%，较上季度提升 1.8 个百分点，主要得益于供应链成本优化。")
        doc.add_heading("二、重点进展", level=1)
        if v2:
            doc.add_paragraph("产品侧完成了新版控制台的全量上线，并开放了 5 个灰度功能的申请入口。")
            doc.add_paragraph("组织侧完成了华东与华南两个大区的拆分，区域负责人已到岗。")
        else:
            doc.add_paragraph("产品侧完成了新版控制台的上线，并开放了 3 个灰度功能的申请入口。")
            doc.add_paragraph("渠道侧与三家头部代理商完成签约，预计 Q4 开始贡献收入。")
        doc.add_heading("三、下季度计划", level=2 if v2 else 1)
        doc.add_paragraph("完成新一代计费系统的设计评审", style="List Bullet")
        if v2:
            doc.add_paragraph("上线客户健康分模型 v2", style="List Bullet")
            doc.add_paragraph("启动海外站点合规评估", style="List Bullet")
        else:
            doc.add_paragraph("上线客户健康分模型", style="List Bullet")
        if v2:
            rows = [("指标", "本季度", "目标"), ("营收（万元）", "5,040", "5,200"), ("毛利率", "63.4%", "62.0%"),
                    ("新签客户", "126", "150"), ("续约率", "91%", "90%"), ("回款天数", "42", "40")]
        else:
            rows = [("指标", "本季度", "目标"), ("营收（万元）", "4,820", "5,200"), ("毛利率", "61.2%", "62.0%"),
                    ("新签客户", "126", "150"), ("续约率", "88%", "90%"), ("客户满意度", "4.6", "4.8")]
        table = doc.add_table(rows=len(rows), cols=3)
        table.style = "Table Grid"
        for i, r in enumerate(rows):
            for j, v in enumerate(r):
                table.cell(i, j).text = v
        doc.save(str(path))

    build(files / "report_v1.docx", v2=False)
    build(files / "report_v2.docx", v2=True)


def build_pptx_pairs(files: Path) -> None:
    from pptx import Presentation

    def bullets(slide, items) -> None:
        tf = slide.placeholders[1].text_frame
        first = True
        for lvl, text in items:
            if first:
                tf.text = text
                tf.paragraphs[0].level = lvl
                first = False
            else:
                p = tf.add_paragraph()
                p.text = text
                p.level = lvl

    def build(path: Path, v2: bool) -> None:
        prs = Presentation()
        # 封面
        s = prs.slides.add_slide(prs.slide_layouts[0])
        s.shapes.title.text = "2026 年 Q3 业务回顾"
        s.placeholders[1].text_frame.text = "经营管理部 · 2026 年 10 月" if v2 else "经营管理部 · 2026 年 7 月"
        # 核心数据
        s = prs.slides.add_slide(prs.slide_layouts[1])
        s.shapes.title.text = "核心数据"
        if v2:
            bullets(s, [(0, "营收 5,040 万元，同比增长 22%"), (0, "毛利率 63.4%，环比提升 2.6 个百分点"),
                        (0, "新签客户 131 家"), (1, "其中企业客户占比 66%"), (0, "续约率 91%"), (0, "回款天数 42 天")])
        else:
            bullets(s, [(0, "营收 4,820 万元，同比增长 18%"), (0, "毛利率 61.2%，环比提升 1.8 个百分点"),
                        (0, "新签客户 126 家"), (1, "其中企业客户占比 64%"), (0, "续约率 88%")])
        if v2:
            # 只在新版本：组织调整
            s = prs.slides.add_slide(prs.slide_layouts[1])
            s.shapes.title.text = "组织调整"
            bullets(s, [(0, "华东、华南两个大区完成拆分"), (0, "区域负责人已到岗")])
        else:
            # 只在旧版本：渠道进展
            s = prs.slides.add_slide(prs.slide_layouts[1])
            s.shapes.title.text = "渠道进展"
            bullets(s, [(0, "三家头部代理商完成签约"), (0, "Q4 开始贡献收入")])
        # 风险与应对
        s = prs.slides.add_slide(prs.slide_layouts[1])
        s.shapes.title.text = "风险与应对"
        if v2:
            bullets(s, [(0, "供应链价格波动"), (1, "已锁定 Q4 与 Q1 主要物料价格"), (0, "汇率波动"),
                        (1, "新增远期结汇额度 3,000 万元"), (0, "海外合规风险"), (1, "已启动站点合规评估")])
        else:
            bullets(s, [(0, "供应链价格波动"), (1, "已锁定 Q4 主要物料价格"), (0, "汇率波动"),
                        (1, "新增远期结汇额度 2,000 万元")])
        prs.save(str(path))

    build(files / "deck_v1.pptx", v2=False)
    build(files / "deck_v2.pptx", v2=True)


def build_xlsx_pairs(files: Path) -> None:
    from openpyxl import Workbook

    def build(path: Path, v2: bool) -> None:
        wb = Workbook()
        ws = wb.active
        ws.title = "预算"
        ws.append(["科目", "Q3 预算", "Q3 实际", "差异"])
        if v2:
            ws.append(["差旅费", 62000, 55100, -6900])
            ws.append(["市场活动", 150000, 171500, 21500])
            ws.append(["云资源", 98000, 95100, -2900])
            ws.append(["外包服务", 40000, 40000, 0])
            ws.append(["培训费", 12000, 12800, 800])
            ws.append(["招聘费", 15000, 14200, -800])
            ws.append(["合计", 377000, 388700, 11700])
        else:
            ws.append(["差旅费", 62000, 58400, -3600])
            ws.append(["市场活动", 150000, 162300, 12300])
            ws.append(["云资源", 98000, 95100, -2900])
            ws.append(["外包服务", 40000, 40000, 0])
            ws.append(["培训费", 12000, 11600, -400])
            ws.append(["合计", 362000, 367400, 5400])
        people = wb.create_sheet("人员")
        people.append(["部门", "人数", "编制"])
        if v2:
            people.append(["研发", 89, 90])
            people.append(["销售", 44, 45])
            people.append(["交付", 28, 30])
            people.append(["市场", 9, 10])
            people.append(["职能", 16, 18])
        else:
            people.append(["研发", 86, 90])
            people.append(["销售", 42, 45])
            people.append(["交付", 28, 30])
            people.append(["职能", 17, 18])
        if v2:
            plan = wb.create_sheet("Q4 计划")
            plan.append(["事项", "负责人", "截止日期"])
            plan.append(["计费系统评审", "王敏", "2026-11-15"])
            plan.append(["海外合规评估", "李强", "2026-12-01"])
        else:
            note = wb.create_sheet("备注")
            note.append(["说明"])
            note.append(["预算口径为不含税金额"])
            note.append(["数据截至 2026-09-30"])
        wb.save(str(path))

    build(files / "budget_v1.xlsx", v2=False)
    build(files / "budget_v2.xlsx", v2=True)


def main() -> None:
    files = ROOT / "files"
    out = ROOT / "out"
    files.mkdir(parents=True, exist_ok=True)
    out.mkdir(parents=True, exist_ok=True)
    build_docx_pairs(files)
    build_pptx_pairs(files)
    build_xlsx_pairs(files)
    for name in ("report", "deck", "budget"):
        old, new = files / f"{name}_v1", files / f"{name}_v2"
        # resolve the real extension (docx / pptx / xlsx)
        matches = sorted(files.glob(f"{name}_v1.*"))
        old = matches[0]
        new = files / (name + "_v2" + old.suffix)
        report = diff_files(old, new)
        write_html(report, out / f"{name}.html")
        (out / f"{name}.txt").write_text(render_text(report), encoding="utf-8")
        (out / f"{name}.json").write_text(
            json.dumps(report.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"{name}: {report.stats.diff_count} changes -> {out / (name + '.html')}")


if __name__ == "__main__":
    main()
