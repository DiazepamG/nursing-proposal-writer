#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
docx_builder_utils.py — 江苏省专科护士开题/结业报告及护理科研标书 Word (.docx) 官方版式底层组件库

解决 python-docx 生成中文护理标书时的 4 大高频排版难题：
1. 中英双字体精准绑定：底层同步写入 w:eastAsia="宋体/黑体" 与 w:ascii/w:hAnsi="Times New Roman"，
   彻底告别生成 Word 打开后中文变成默认“等线/Calibri”的问题；
2. 官方段落与字号契约：内置正文（小四 12pt、1.5 倍行距、首行缩进 2 字符）、图表题与参考文献（五号 10.5pt、1.5 倍行距）、
   学习体会标题（宋体三号 16pt）、开题内封题目（黑体小一号 24pt / 黑体小二号 18pt）标准构造器；
3. 结业报告分节与居中页码控制：支持“前置节（外封面、学员信息表、目录）无页码 + 从‘学习体会’（或正文第 1 页）断开页脚链接并重新从 1 起算居中阿拉伯数字页码”；
4. 标准学术三线表与原生技术路线图：一键生成顶底 1.5pt、表头下 0.75pt、无竖线的标准三线表，以及无需依赖外部截图的 Word 原生单向箭头技术路线图（自动拦截“撰写/发表论文”禁词）。

用法（供生成 .docx 的脚本直接 import 调用）：
  from docx_builder_utils import (
      create_official_document,
      start_numbered_body_section,
      add_heading_cn,
      add_body_paragraph,
      add_three_line_table,
      add_native_roadmap_table,
  )
"""

from __future__ import annotations

import re
from typing import List, Optional, Sequence, Tuple

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


ROADMAP_FORBIDDEN_RE = re.compile(
    r"撰写论文|发表论文|撰写发表论文|论文撰写|论文发表|申报奖项|成果申报|报奖"
)


def set_run_fonts(
    run,
    cn_font: str = "宋体",
    en_font: str = "Times New Roman",
    size_pt: float = 12.0,
    bold: bool = False,
    superscript: bool = False,
    color_rgb: Tuple[int, int, int] = (0, 0, 0),
) -> None:
    """为单个 Run 强制绑定中文字体（w:eastAsia）与西文/数字字体（w:ascii / w:hAnsi）。"""
    run.font.name = en_font
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.font.superscript = superscript
    run.font.color.rgb = RGBColor(*color_rgb)

    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), en_font)
    rfonts.set(qn("w:hAnsi"), en_font)
    rfonts.set(qn("w:cs"), en_font)
    rfonts.set(qn("w:eastAsia"), cn_font)


def create_official_document() -> Document:
    """初始化符合 A4 标准页边距与小四宋体+Times New Roman 默认样式的空白 Word 文档。"""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.17)
    sec.right_margin = Cm(3.17)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12.0)
    rpr = normal._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:eastAsia"), "宋体")

    pf = normal.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    return doc


def _append_page_number_field(paragraph) -> None:
    """在页脚段落插入居中的 Word 原生 PAGE 域代码（Times New Roman 五号）。"""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_begin = paragraph.add_run()
    set_run_fonts(run_begin, size_pt=10.5)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run_begin._r.append(fld_begin)

    run_instr = paragraph.add_run()
    set_run_fonts(run_instr, size_pt=10.5)
    instr = OxmlElement("w:instrText")
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = " PAGE "
    run_instr._r.append(instr)

    run_sep = paragraph.add_run()
    set_run_fonts(run_sep, size_pt=10.5)
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    run_sep._r.append(fld_sep)

    run_val = paragraph.add_run("1")
    set_run_fonts(run_val, size_pt=10.5)

    run_end = paragraph.add_run()
    set_run_fonts(run_end, size_pt=10.5)
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run_end._r.append(fld_end)


def enable_page_numbering_on_section(section, restart_at_one: bool = True) -> None:
    """在指定 Section 启用底部居中阿拉伯数字页码，可选重置起始页码为 1。"""
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.text = ""
    _append_page_number_field(p)

    if restart_at_one:
        sect_pr = section._sectPr
        pg_num = sect_pr.find(qn("w:pgNumType"))
        if pg_num is None:
            pg_num = OxmlElement("w:pgNumType")
            sect_pr.append(pg_num)
        pg_num.set(qn("w:start"), "1")
        pg_num.set(qn("w:fmt"), "decimal")


def start_numbered_body_section(doc: Document):
    """
    模式 1（结业报告全套包）专用：
    保持第 1 节（外封面、学员信息表、目录）无页码，插入下一页分节符开启第 2 节（从“学习体会”第 1 页起），
    断开与上一节的页脚关联，并强制从阿拉伯数字 1 起算居中页码。
    """
    sec0 = doc.sections[0]
    sec0.footer.is_linked_to_previous = False
    for p in sec0.footer.paragraphs:
        p.text = ""

    new_sec = doc.add_section(WD_SECTION.NEW_PAGE)
    enable_page_numbering_on_section(new_sec, restart_at_one=True)
    return new_sec


def add_heading_cn(
    doc: Document,
    text: str,
    size_pt: float = 12.0,
    cn_font: str = "宋体",
    bold: bool = True,
    align=WD_ALIGN_PARAGRAPH.LEFT,
    space_before_pt: float = 6.0,
    space_after_pt: float = 3.0,
):
    """添加各级中文标题（无首行缩进，1.5 倍行距）。"""
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.first_line_indent = Pt(0)
    pf.space_before = Pt(space_before_pt)
    pf.space_after = Pt(space_after_pt)
    r = p.add_run(text)
    set_run_fonts(r, cn_font=cn_font, size_pt=size_pt, bold=bold)
    return p


def add_body_paragraph(
    doc: Document,
    text: str,
    size_pt: float = 12.0,
    first_line_indent_chars: int = 2,
    bold_prefix: Optional[str] = None,
    align=WD_ALIGN_PARAGRAPH.JUSTIFY,
):
    """添加标准正文或参考文献段落（默认小四 12pt，首行缩进 2 字符 = 24pt，1.5 倍行距）。"""
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.first_line_indent = Pt(size_pt * first_line_indent_chars) if first_line_indent_chars > 0 else Pt(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)

    if bold_prefix:
        rp = p.add_run(bold_prefix)
        set_run_fonts(rp, size_pt=size_pt, bold=True)
    r = p.add_run(text)
    set_run_fonts(r, size_pt=size_pt, bold=False)
    return p


def _set_cell_borders(cell, top=None, bottom=None, left=None, right=None) -> None:
    """底层设置单元格四周边框（用于构造标准学术三线表）。"""
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = tc_pr.find(qn("w:tcBorders"))
    if tc_borders is None:
        tc_borders = OxmlElement("w:tcBorders")
        tc_pr.append(tc_borders)

    for edge, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        old = tc_borders.find(qn(f"w:{edge}"))
        if old is not None:
            tc_borders.remove(old)
        el = OxmlElement(f"w:{edge}")
        if spec is None:
            el.set(qn("w:val"), "none")
        else:
            val, sz_eighths, color = spec
            el.set(qn("w:val"), val)
            el.set(qn("w:sz"), str(sz_eighths))  # 1 pt = 8 eighths (1.5pt=12, 0.75pt=6)
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color)
        tc_borders.append(el)


def add_three_line_table(
    doc: Document,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    caption: Optional[str] = None,
    col_widths_cm: Optional[Sequence[float]] = None,
):
    """
    生成标准学术三线表：
    - 表题在表上（五号宋体居中，1.5 倍行距）；
    - 顶线与底线：1.5 pt（sz=12）黑色实线；表头栏目下线：0.75 pt（sz=6）黑色实线；无任何竖线与内部横线；
    - 表内文字：五号（10.5 pt）宋体 + Times New Roman，1.5 倍行距。
    """
    if caption:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.line_spacing = 1.5
        cp.paragraph_format.first_line_indent = Pt(0)
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cr = cp.add_run(caption)
        set_run_fonts(cr, size_pt=10.5, bold=True)

    n_cols = len(headers)
    table = doc.add_table(rows=1 + len(rows), cols=n_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # 清空表格默认全局网格边框
    tbl_pr = table._tbl.tblPr
    old_borders = tbl_pr.find(qn("w:tblBorders"))
    if old_borders is not None:
        tbl_pr.remove(old_borders)
    tbl_borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "none")
        tbl_borders.append(e)
    tbl_pr.append(tbl_borders)

    heavy = ("single", 12, "000000")  # 1.5 pt
    light = ("single", 6, "000000")   # 0.75 pt

    # 表头行
    hdr_cells = table.rows[0].cells
    for j, h_text in enumerate(headers):
        cell = hdr_cells[j]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        bottom_rule = heavy if len(rows) == 0 else light
        _set_cell_borders(cell, top=heavy, bottom=bottom_rule, left=None, right=None)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.first_line_indent = Pt(0)
        r = p.add_run(str(h_text))
        set_run_fonts(r, size_pt=10.5, bold=True)

    # 数据行
    total_data = len(rows)
    for i, row_data in enumerate(rows):
        row_cells = table.rows[i + 1].cells
        is_last = i == total_data - 1
        for j in range(n_cols):
            cell = row_cells[j]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_borders(
                cell,
                top=None,
                bottom=heavy if is_last else None,
                left=None,
                right=None,
            )
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.first_line_indent = Pt(0)
            val = row_data[j] if j < len(row_data) else ""
            r = p.add_run(str(val))
            set_run_fonts(r, size_pt=10.5, bold=False)

    if col_widths_cm:
        for row in table.rows:
            for j, w_cm in enumerate(col_widths_cm):
                if j < len(row.cells):
                    row.cells[j].width = Cm(w_cm)

    return table


def add_native_roadmap_table(
    doc: Document,
    stages: Sequence[Tuple[str, Sequence[str]]],
    figure_caption: str = "图 1  本研究技术路线图",
):
    """
    在 Word 中原生绘制结构化“左侧阶段标签 + 右侧单向箭头模块框”技术路线图（无需外部绘图软件截图，永不失真）。
    内置红线守卫：若任何节点包含“撰写论文 / 发表论文 / 申报奖项”，直接抛出 ValueError 拦截！

    参数 stages 示例：
      [
          ("第一阶段：前期准备", ["中英文八大数据库文献检索与理论框架构建", "研究工具遴选、专家评议与预调查（n=30）"]),
          ("第二阶段：量性调查", ["多中心样本抽样与质量控制 → 问卷发放与双人核查"]),
          ("第三阶段：质性访谈", ["按量性得分高低最大差异目的抽样 → 半结构式深度访谈至信息饱和"]),
          ("第四阶段：统计与整合", ["SPSS 量性统计分析 + NVivo 质性主题编码", "联合展示（Joint Display）整合量性与质性研究结果，得出结论"]),
      ]
    """
    for stage_name, steps in stages:
        for st in steps:
            if ROADMAP_FORBIDDEN_RE.search(st) or ROADMAP_FORBIDDEN_RE.search(stage_name):
                raise ValueError(
                    f"技术路线图一票否决红线拦截：节点“{st}”包含禁词（撰写/发表论文或报奖）！"
                    "最后一框必须严格止于“统计分析”或“整合量性与质性研究结果，得出结论”。"
                )

    flat_rows: List[Tuple[str, str, bool]] = []  # (stage_label, box_text, is_arrow_row)
    for s_idx, (stage_name, steps) in enumerate(stages):
        for k, step_text in enumerate(steps):
            label = stage_name if k == 0 else ""
            flat_rows.append((label, step_text, False))
            is_very_last = (s_idx == len(stages) - 1) and (k == len(steps) - 1)
            if not is_very_last:
                flat_rows.append(("", "↓", True))

    table = doc.add_table(rows=len(flat_rows), cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    box_border = ("single", 6, "333333")
    stage_border = ("single", 8, "1F4E79")

    for r_idx, (st_label, txt, is_arrow) in enumerate(flat_rows):
        c_left, c_right = table.rows[r_idx].cells[0], table.rows[r_idx].cells[1]
        c_left.width = Cm(3.8)
        c_right.width = Cm(10.5)
        c_left.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        c_right.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        if st_label:
            _set_cell_borders(c_left, top=stage_border, bottom=stage_border, left=stage_border, right=stage_border)
            pl = c_left.paragraphs[0]
            pl.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pl.paragraph_format.line_spacing = 1.25
            pl.paragraph_format.first_line_indent = Pt(0)
            rl = pl.add_run(st_label)
            set_run_fonts(rl, cn_font="黑体", size_pt=10.5, bold=True, color_rgb=(31, 78, 121))
        else:
            _set_cell_borders(c_left, top=None, bottom=None, left=None, right=None)

        pr = c_right.paragraphs[0]
        pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pr.paragraph_format.line_spacing = 1.25
        pr.paragraph_format.first_line_indent = Pt(0)
        if is_arrow:
            _set_cell_borders(c_right, top=None, bottom=None, left=None, right=None)
            rr = pr.add_run("↓")
            set_run_fonts(rr, size_pt=12.0, bold=True)
        else:
            _set_cell_borders(c_right, top=box_border, bottom=box_border, left=box_border, right=box_border)
            rr = pr.add_run(txt)
            set_run_fonts(rr, size_pt=10.5, bold=False)

    fp = doc.add_paragraph()
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.paragraph_format.line_spacing = 1.5
    fp.paragraph_format.first_line_indent = Pt(0)
    fp.paragraph_format.space_before = Pt(4)
    fp.paragraph_format.space_after = Pt(6)
    fr = fp.add_run(figure_caption)
    set_run_fonts(fr, size_pt=10.5, bold=True)
    return table
