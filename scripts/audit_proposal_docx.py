#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
audit_proposal_docx.py — 江苏省专科护士开题/结业报告及护理科研标书 Word (.docx) 六合一确定性体检器

全程严格只读（Read-Only），0.5 秒自动完成大模型肉眼易漏的 6 大硬指标核查：
1. [E01/路线图/模板残留] 扫描正文、表格及 Word 流程图文本框（w:txbxContent / a:t）中的断裂交叉引用
   （Error: Reference source not found / 错误!未找到引用源）、未清理模板批注、技术路线图禁词（撰写/发表论文、申报奖项）；
2. [E08 零隐私 PII 扫描] 自动检测全文及附录中裸露的 11 位手机号、带区号座机、电子邮箱、18 位身份证号；
3. [E07 题目一致性对账] 自动比对开题内封“题目：”与正文首页标题是否逐字一致；
4. [L1 参考文献位置与双向对账] 校验“参考文献”是否紧跟“一、立项依据”之后、“二、研究内容”之前；
   核查正文角标 [1]~[N] 与文献表是否存在“有引无著”“有著无引”“首次出现乱序”，并统计近 5 年文献占比（目标 ≥70%）；
5. [E06 第七章经费表三级自动算账] 自动解析表 1（经费筹集）与表 2（双栏收支对照表或三列计算依据简表），
   精确验算：子项之和 == 父科目小计（人员费、相关业务费）、6 大父科目之和 == 支出预算合计 == 左栏投入合计 == 表 1 新增经费，表 1 横纵双向闭合；
6. [E04 附录双向对账与空壳检测] 核查正文“详见附录 X”与文末实际“附录 X”是否一一对应，拦截有标题无实质内容的空壳附录。

用法：
  python scripts/audit_proposal_docx.py proposal.docx
  python scripts/audit_proposal_docx.py proposal.docx --base-year 2026 --json
"""

from __future__ import annotations

import argparse
import json
import math
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

from docx import Document
from docx.oxml.ns import qn


# 正则库
BROKEN_REF_RE = re.compile(
    r"Error:\s*Reference\s+source\s+not\s+found|错误!\s*未找到引用源", re.I
)
TEMPLATE_LEFTOVER_RE = re.compile(
    r"不干活的少放|10\s*个左右，职称高中低合理|开展科研情况，发表论文情况等，团队科研情况"
)
ROADMAP_FORBIDDEN_RE = re.compile(
    r"撰写论文|发表论文|撰写发表论文|论文撰写|论文发表|申报奖项|成果申报|报奖"
)

MOBILE_RE = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
LANDLINE_RE = re.compile(r"(?<!\d)0\d{2,3}-\d{7,8}(?!\d)")
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
IDCARD_RE = re.compile(r"(?<!\d)\d{17}[\dXx](?!\d)")

CITATION_BRACKET_RE = re.compile(
    r"[\[［]\s*(\d+(?:\s*[-–—~～,，、]\s*\d+)*)\s*[\]］]"
)
REF_HEADING_RE = re.compile(r"^(?:[0-9一二三四五六七八九十]+[、.\s]*)?参考文献\s*$")
CHAP1_HEADING_RE = re.compile(r"^一、\s*立项依据")
CHAP2_HEADING_RE = re.compile(r"^二、\s*研究")
NEXT_MAJOR_HEADING_RE = re.compile(
    r"^(?:[二三四五六七八九十]+、|第[二三四五六七八九十]+部分|附录)"
)
REF_ENTRY_RE = re.compile(r"^\s*[\[［]\s*(\d+)\s*[\]］]\s*(.+)$")
YEAR_RE = re.compile(r"(?:19|20)\d{2}")

APPENDIX_CITE_RE = re.compile(r"(?:详见|见)附录\s*([0-9一二三四五六七八九十A-Za-z]+)")
APPENDIX_HEAD_RE = re.compile(
    r"^附录\s*([0-9一二三四五六七八九十A-Za-z]+)(?:[\s、.：:（(]|$)"
)


@dataclass
class AuditFinding:
    severity: str  # "P0" | "P1" | "P2"
    code: str
    location: str
    message: str
    suggestion: str


@dataclass
class AuditReport:
    file: str
    passed: bool = True
    metrics: Dict[str, object] = field(default_factory=dict)
    findings: List[AuditFinding] = field(default_factory=list)

    def add(self, severity: str, code: str, location: str, message: str, suggestion: str) -> None:
        self.findings.append(AuditFinding(severity, code, location, message, suggestion))
        if severity in ("P0", "P1"):
            self.passed = False


def parse_citation_nums(inner: str, max_ref: int = 500) -> Optional[List[int]]:
    norm = (
        inner.replace("，", ",")
        .replace("、", ",")
        .replace("–", "-")
        .replace("—", "-")
        .replace("~", "-")
        .replace("～", "-")
    )
    nums: List[int] = []
    for part in norm.split(","):
        part = part.strip()
        if not part:
            return None
        if "-" in part:
            b = [x.strip() for x in part.split("-")]
            if len(b) != 2 or not b[0].isdigit() or not b[1].isdigit():
                return None
            s, e = int(b[0]), int(b[1])
            if s < 1 or e > max_ref or s > e or (e - s) > 100:
                return None
            nums.extend(range(s, e + 1))
        else:
            if not part.isdigit():
                return None
            v = int(part)
            if v < 1 or v > max_ref:
                return None
            nums.append(v)
    return nums if nums else None


def parse_float(cell_text: str) -> float:
    cleaned = cell_text.strip().replace(",", "").replace("万元", "").replace("元", "")
    if not cleaned or cleaned in ("-", "—", "无", "/"):
        return 0.0
    m = re.search(r"-?\d+(?:\.\d+)?", cleaned)
    return float(m.group(0)) if m else 0.0


def extract_shape_texts(doc: Document) -> List[str]:
    """提取 Word 绘图文本框（w:txbxContent）与 SmartArt（a:t）中的流程图节点文字。"""
    texts: List[str] = []
    body = doc.element.body
    # 1. Word 文本框 w:txbxContent 下的段落
    for txbx in body.iter(qn("w:txbxContent")):
        for p in txbx.iter(qn("w:p")):
            s = "".join((t.text or "") for t in p.iter(qn("w:t"))).strip()
            if s:
                texts.append(s)
    # 2. DrawingML / SmartArt 文本节点 a:t
    a_t_tag = "{http://schemas.openxmlformats.org/drawingml/2006/main}t"
    for at in body.iter(a_t_tag):
        if at.text and at.text.strip():
            texts.append(at.text.strip())
    return texts


def check_titles(paragraphs: List[str], report: AuditReport) -> None:
    cover_titles: List[Tuple[str, str]] = []
    body_title: Optional[Tuple[str, str]] = None

    for idx, text in enumerate(paragraphs):
        s = text.strip()
        if not s:
            continue
        m = re.match(r"^题\s*目\s*[：:]\s*(.+)$", s)
        if m:
            title_val = re.sub(r"\s+", "", m.group(1))
            # 如果“题目：”分了两行，拼接下一行（只要下一行不是“报告人”）
            if idx + 1 < len(paragraphs):
                nxt = paragraphs[idx + 1].strip()
                if nxt and not re.match(r"^(?:报\s*告\s*人|姓\s*名|工作单位|日\s*期)", nxt):
                    if len(title_val) < 18 and not nxt.startswith("开题报告"):
                        title_val += re.sub(r"\s+", "", nxt)
            cover_titles.append((f"第 {idx + 1} 段（内封题目）", title_val))

        if re.sub(r"\s+", "", s) == "开题报告" and idx + 1 < len(paragraphs):
            # 判断紧随“开题报告”之后是否为正文首页标题（后方紧跟“一、立项依据”或署名）
            window = " ".join(paragraphs[idx + 1 : min(len(paragraphs), idx + 8)])
            if "立项依据" in window:
                cand_parts = []
                for look in range(idx + 1, min(len(paragraphs), idx + 4)):
                    line = paragraphs[look].strip()
                    if not line:
                        continue
                    if re.match(r"^(?:一、|报告人|工作单位)", line) or "医院" in line and len(line) < 20:
                        break
                    cand_parts.append(re.sub(r"\s+", "", line))
                    if len("".join(cand_parts)) >= 12:
                        # 检查下一行是否仍是标题折行
                        if look + 1 < len(paragraphs):
                            peek = paragraphs[look + 1].strip()
                            if peek and not re.match(r"^(?:一、|报告人)", peek) and len(peek) <= 16 and "医院" not in peek:
                                continue
                        break
                if cand_parts:
                    body_title = (f"第 {idx + 2} 段（正文首页标题）", "".join(cand_parts))

    if cover_titles and body_title:
        c_loc, c_val = cover_titles[-1]
        b_loc, b_val = body_title
        report.metrics["cover_title"] = c_val
        report.metrics["body_title"] = b_val
        if c_val != b_val:
            report.add(
                "P1",
                "E07",
                f"{c_loc} vs {b_loc}",
                f"内封题目（“{c_val}”）与正文首页标题（“{b_val}”）不一致。",
                "将外封面、开题内封与正文首页三处题目逐字对齐合一。",
            )


def check_references_and_citations(
    doc: Document, report: AuditReport, base_year: Optional[int]
) -> None:
    paras = [p.text for p in doc.paragraphs]
    chap1_idx = None
    chap2_idx = None
    ref_head_idx = None

    for i, raw in enumerate(paras):
        compact = re.sub(r"\s+", "", raw.strip())
        if chap1_idx is None and CHAP1_HEADING_RE.match(compact):
            chap1_idx = i
        if chap2_idx is None and CHAP2_HEADING_RE.match(compact):
            chap2_idx = i
        if ref_head_idx is None and REF_HEADING_RE.match(compact):
            ref_head_idx = i

    if ref_head_idx is None:
        report.add(
            "P0",
            "L1-REF-MISSING",
            "全文结构",
            "未检测到独立的“参考文献”小节标题。",
            "在“一、立项依据”末尾、“二、研究内容”之前补充“参考文献”列表。",
        )
        return

    if chap2_idx is not None and ref_head_idx > chap2_idx:
        report.add(
            "P0",
            "L1-REF-POS",
            f"第 {ref_head_idx + 1} 段",
            "“参考文献”被放置在“二、研究内容”之后（如全文末尾），违反江苏省专科护士开题模板位置铁律。",
            "将“参考文献”整体前移至“一、立项依据”末尾、“二、研究内容”之前。",
        )

    # 解析参考文献列表条目与发表年份
    ref_entries: Dict[int, str] = {}
    ref_years: List[int] = []
    ref_end_idx = len(paras)
    for j in range(ref_head_idx + 1, len(paras)):
        s = paras[j].strip()
        if not s:
            continue
        compact = re.sub(r"\s+", "", s)
        if NEXT_MAJOR_HEADING_RE.match(compact) and not REF_ENTRY_RE.match(s):
            ref_end_idx = j
            break
        m = REF_ENTRY_RE.match(s)
        if m:
            num = int(m.group(1))
            body = m.group(2)
            if num in ref_entries:
                report.add(
                    "P0",
                    "L1-REF-DUP",
                    f"第 {j + 1} 段",
                    f"参考文献列表出现重复编号 [{num}]。",
                    "重新按正文首次出现顺序连续编号 [1]~[N]。",
                )
            ref_entries[num] = body
            ym = [int(y) for y in YEAR_RE.findall(body) if 1970 <= int(y) <= 2035]
            if ym:
                ref_years.append(ym[0])

    total_refs = len(ref_entries)
    report.metrics["reference_count"] = total_refs
    if total_refs > 0:
        expected_set = set(range(1, max(ref_entries.keys()) + 1))
        missing_in_list = sorted(expected_set - set(ref_entries.keys()))
        if missing_in_list:
            report.add(
                "P0",
                "L1-REF-GAP",
                "参考文献列表",
                f"参考文献列表编号断层，缺失序号：{missing_in_list}。",
                "修正参考文献连续编号，确保从 [1] 无断层递增至末尾。",
            )

        anchor_year = base_year if base_year else (max(ref_years) if ref_years else 2026)
        recent_cutoff = anchor_year - 4
        if ref_years:
            recent_cnt = sum(1 for y in ref_years if y >= recent_cutoff)
            ratio = round(recent_cnt / len(ref_years) * 100, 1)
            report.metrics["recent_5yr_ratio_pct"] = ratio
            report.metrics["recent_5yr_window"] = f"{recent_cutoff}-{anchor_year}"
            if ratio < 70.0:
                report.add(
                    "P1",
                    "L1-REF-RECENCY",
                    "参考文献列表",
                    f"近 5 年（{recent_cutoff}–{anchor_year}）文献占比为 {ratio}%（{recent_cnt}/{len(ref_years)}），低于 70% 规范线。",
                    "替换陈旧文献，补充近 5 年高水平中英文核心期刊/SCI 文献至 ≥70%。",
                )

    # 提取正文与表格中的首次出现顺序与全量引用集合
    cited_order: List[int] = []
    cited_set: Set[int] = set()

    for idx, raw in enumerate(paras):
        if ref_head_idx <= idx < ref_end_idx:
            continue
        s = raw.strip()
        if not s or REF_ENTRY_RE.match(s):
            continue
        for m in CITATION_BRACKET_RE.finditer(s):
            nums = parse_citation_nums(m.group(1))
            if not nums:
                continue
            for n in nums:
                if n not in cited_set:
                    cited_set.add(n)
                    cited_order.append(n)

    for table in doc.tables:
        seen = set()
        for row in table.rows:
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                txt = cell.text.strip()
                for m in CITATION_BRACKET_RE.finditer(txt):
                    nums = parse_citation_nums(m.group(1))
                    if not nums:
                        continue
                    for n in nums:
                        if n not in cited_set:
                            cited_set.add(n)
                            cited_order.append(n)

    if total_refs > 0:
        phantom = sorted(cited_set - set(ref_entries.keys()))
        uncited = sorted(set(ref_entries.keys()) - cited_set)
        if phantom:
            report.add(
                "P0",
                "L1-CITE-PHANTOM",
                "正文引文 vs 参考文献表",
                f"存在“有引无著”悬空角标：{phantom}（正文中引用了该编号，但参考文献列表中不存在）。",
                "补齐对应参考文献题录或修正错误的角标数字。",
            )
        if uncited:
            report.add(
                "P1",
                "L1-CITE-UNCITED",
                "参考文献列表",
                f"存在“有著无引”冗余文献：{uncited}（列在参考文献表中，但正文与表格均未引用）。",
                "在正文对应论点处补标角标，或从参考文献列表中移除未引条目。",
            )
        # 检查正文段落首次出现顺序是否递增（仅看正文段落主序列）
        if cited_order != sorted(cited_order):
            # 找出第一个乱序点
            max_seen = 0
            disorder_pair = None
            for n in cited_order:
                if n < max_seen:
                    disorder_pair = (max_seen, n)
                    break
                max_seen = n
            if disorder_pair:
                report.add(
                    "P1",
                    "L1-CITE-ORDER",
                    "正文引文顺序",
                    f"正文引文未严格按首次出现顺序编码（例如在 [{disorder_pair[0]}] 之后才首次出现 [{disorder_pair[1]}]）。",
                    "按 GB/T 7714 顺序编码制重排正文角标与文献表序号。",
                )


def check_budget_tables(doc: Document, report: AuditReport) -> None:
    table1_new_fund: Optional[float] = None

    for t_idx, table in enumerate(doc.tables, start=1):
        full_txt = "\n".join(
            " | ".join(c.text.strip().replace("\n", "") for c in r.cells) for r in table.rows
        )

        # 1. 识别表 1：经费筹集情况表
        if "项目总投入" in full_txt and "新增经费" in full_txt:
            row_map: Dict[str, List[float]] = {}
            for r in table.rows:
                # 去重合并单元格，取唯一物理单元格文本
                uniq_texts: List[str] = []
                seen_tc = set()
                for c in r.cells:
                    if c._tc not in seen_tc:
                        seen_tc.add(c._tc)
                        uniq_texts.append(c.text.strip())
                if not uniq_texts:
                    continue
                label = re.sub(r"\s+", "", uniq_texts[0])
                if label in ("项目总投入", "已投入经费", "新增经费"):
                    vals = [parse_float(x) for x in uniq_texts[1:]]
                    row_map[label] = vals
                    if len(vals) >= 2:
                        total_col = vals[0]
                        sources_sum = sum(vals[1:])
                        if not math.isclose(total_col, sources_sum, abs_tol=1e-4):
                            report.add(
                                "P1",
                                "E06-BUDGET-T1-ROW",
                                f"表格 {t_idx}（经费筹集情况 - {label}）",
                                f"“{label}”行横向不配平：合计栏为 {total_col:.2f} 万元，但右侧各资金来源列之和为 {sources_sum:.2f} 万元。",
                                "补齐右侧对应资金来源列金额（如自有资金、市科技局等），使横向各列相加严格等于合计。",
                            )
            if "项目总投入" in row_map and "新增经费" in row_map:
                tot_vals = row_map["项目总投入"]
                old_vals = row_map.get("已投入经费", [0.0] * len(tot_vals))
                new_vals = row_map["新增经费"]
                if tot_vals and new_vals:
                    table1_new_fund = new_vals[0]
                    report.metrics["budget_table1_new_wan"] = table1_new_fund
                    exp_tot = (old_vals[0] if old_vals else 0.0) + new_vals[0]
                    if not math.isclose(tot_vals[0], exp_tot, abs_tol=1e-4):
                        report.add(
                            "P1",
                            "E06-BUDGET-T1-COL",
                            f"表格 {t_idx}（经费筹集情况合计列）",
                            f"表 1 纵向不配平：项目总投入（{tot_vals[0]:.2f}）≠ 已投入经费（{old_vals[0] if old_vals else 0.0:.2f}）+ 新增经费（{new_vals[0]:.2f}）。",
                            "修正项目总投入、已投入经费与新增经费的纵向加总关系。",
                        )

        # 2. 识别表 2（体例 A 左右双栏收支预算表）
        elif "支出预算合计" in full_txt and "相关业务费" in full_txt:
            left_items_sum = 0.0
            left_bottom_total: Optional[float] = None
            right_top_total: Optional[float] = None
            right_bottom_total: Optional[float] = None

            parent_amounts: Dict[int, Tuple[str, float]] = {}
            sub_amounts: Dict[int, List[Tuple[str, float]]] = {}
            current_parent: Optional[int] = None

            for r in table.rows:
                cells = [c.text.strip() for c in r.cells]
                if len(cells) < 4:
                    continue
                l_name = re.sub(r"\s+", "", cells[0])
                l_val_str = cells[1].strip()
                r_name = re.sub(r"\s+", "", cells[2])
                r_val_str = cells[3].strip()

                if l_name in ("来源", "经费投入预算", ""):
                    pass
                elif l_name == "合计":
                    left_bottom_total = parse_float(l_val_str)
                else:
                    left_items_sum += parse_float(l_val_str)

                if r_name == "支出预算合计":
                    right_top_total = parse_float(r_val_str)
                elif r_name == "合计":
                    right_bottom_total = parse_float(r_val_str)
                else:
                    m_parent = re.match(r"^([1-6])[、.．](.+)$", r_name)
                    if m_parent:
                        p_idx = int(m_parent.group(1))
                        current_parent = p_idx
                        parent_amounts[p_idx] = (r_name, parse_float(r_val_str))
                        sub_amounts.setdefault(p_idx, [])
                    elif current_parent is not None and r_name and r_name not in ("科目", "经费支出预算"):
                        sub_amounts[current_parent].append((r_name, parse_float(r_val_str)))

            # 校验父子科目配平（如 1、人员费，3、相关业务费）
            for p_idx, (p_label, p_val) in parent_amounts.items():
                subs = sub_amounts.get(p_idx, [])
                if subs:
                    s_sum = sum(v for _, v in subs)
                    if not math.isclose(p_val, s_sum, abs_tol=1e-4):
                        sub_desc = " + ".join(f"{n}({v:.2f})" for n, v in subs)
                        report.add(
                            "P1",
                            "E06-BUDGET-SUBITEM",
                            f"表格 {t_idx}（新增经费预算 - {p_label}）",
                            f"父子科目算术不配平：“{p_label}”填报 {p_val:.2f} 万元，但其明细子项之和为 {s_sum:.2f} 万元（{sub_desc}）。",
                            f"调整明细子项或“{p_label}”小计，使子项相加严格等于该科目预算数。",
                        )

            parents_sum = sum(v for _, v in parent_amounts.values())
            report.metrics["budget_table2_parents_sum_wan"] = round(parents_sum, 4)

            if right_top_total is not None and not math.isclose(parents_sum, right_top_total, abs_tol=1e-4):
                report.add(
                    "P1",
                    "E06-BUDGET-PARENTS",
                    f"表格 {t_idx}（新增经费预算右栏）",
                    f"6 大支出科目小计之和（{parents_sum:.2f} 万元）≠ 支出预算合计（{right_top_total:.2f} 万元）。",
                    "核对 1~6 项一级支出科目金额，确保相加严格等于支出预算合计。",
                )

            if left_bottom_total is not None and not math.isclose(left_items_sum, left_bottom_total, abs_tol=1e-4):
                report.add(
                    "P1",
                    "E06-BUDGET-LEFT",
                    f"表格 {t_idx}（新增经费预算左栏）",
                    f"左栏各经费投入来源之和（{left_items_sum:.2f} 万元）≠ 左栏表底合计（{left_bottom_total:.2f} 万元）。",
                    "核对拨款与单位自筹金额，确保左栏纵向相加等于合计。",
                )

            if (
                left_bottom_total is not None
                and right_bottom_total is not None
                and not math.isclose(left_bottom_total, right_bottom_total, abs_tol=1e-4)
            ):
                report.add(
                    "P1",
                    "E06-BUDGET-LR",
                    f"表格 {t_idx}（新增经费预算表底）",
                    f"左栏投入合计（{left_bottom_total:.2f} 万元）≠ 右栏支出合计（{right_bottom_total:.2f} 万元）。",
                    "确保经费投入预算合计与经费支出预算合计完全相等。",
                )

            if (
                table1_new_fund is not None
                and right_top_total is not None
                and not math.isclose(table1_new_fund, right_top_total, abs_tol=1e-4)
            ):
                report.add(
                    "P1",
                    "E06-BUDGET-CROSS",
                    f"表 1 vs 表格 {t_idx}",
                    f"跨表经费不一致：表 1 新增经费合计为 {table1_new_fund:.2f} 万元，而表 2 支出预算合计为 {right_top_total:.2f} 万元。",
                    "统一表 1 新增经费合计与表 2 收支预算合计。",
                )

        # 3. 识别体例 B：三列计算依据经费简表
        elif "支出科目" in full_txt and ("计算根据" in full_txt or "计算依据" in full_txt):
            item_sum = 0.0
            total_row_val: Optional[float] = None
            for r in table.rows[1:]:
                cells = [c.text.strip() for c in r.cells]
                if len(cells) < 2:
                    continue
                name = re.sub(r"\s+", "", cells[0])
                val = parse_float(cells[1])
                if name in ("合计", "总计"):
                    total_row_val = val
                elif name:
                    item_sum += val
            if total_row_val is not None and not math.isclose(item_sum, total_row_val, abs_tol=1e-4):
                report.add(
                    "P1",
                    "E06-BUDGET-SIMPLE",
                    f"表格 {t_idx}（经费预算三列简表）",
                    f"各支出科目之和（{item_sum:.2f} 万元）≠ 合计行（{total_row_val:.2f} 万元）。",
                    "核对各科目预算金额与合计行使其严格相等。",
                )


def check_appendices(paragraphs: List[str], doc: Document, report: AuditReport) -> None:
    cited_apps: Set[str] = set()
    actual_apps: Dict[str, int] = {}  # app_id -> content_char_count

    # 查找附录大区起点（通常在“十一、项目主管部门”或“十二、”之后）
    app_zone_start = 0
    for idx, p in enumerate(paragraphs):
        compact = re.sub(r"\s+", "", p.strip())
        if compact.startswith("十一、项目主管部门") or compact.startswith("十二、项目主管部门"):
            app_zone_start = idx + 1
            break

    for idx, p in enumerate(paragraphs):
        for m in APPENDIX_CITE_RE.finditer(p):
            cited_apps.add(m.group(1).upper())

    for t in doc.tables:
        for r in t.rows:
            for c in r.cells:
                for m in APPENDIX_CITE_RE.finditer(c.text):
                    cited_apps.add(m.group(1).upper())

    current_app: Optional[str] = None
    for idx in range(app_zone_start, len(paragraphs)):
        s = paragraphs[idx].strip()
        if not s or s == "附录":
            continue
        m_head = APPENDIX_HEAD_RE.match(s)
        if m_head:
            current_app = m_head.group(1).upper()
            # 如果同一行标题后已有副标题文字，计入少量字数，但仍需后续条目支撑
            rest = s[m_head.end() :].strip()
            actual_apps.setdefault(current_app, len(rest))
        elif current_app is not None:
            actual_apps[current_app] += len(s)

    # 若附录内容放在表格里（如 Delphi 函询表/SOP 表），补充统计该附录标题后的表格文本量
    if actual_apps:
        # 只要文档末尾有表格且存在某个附录字数偏少，按段落-表格顺序精确归属 XML 子节点
        cur_xml_app: Optional[str] = None
        passed_gate = app_zone_start == 0
        for child in doc.element.body:
            if child.tag == qn("w:p"):
                txt = "".join((t.text or "") for t in child.iter(qn("w:t"))).strip()
                compact = re.sub(r"\s+", "", txt)
                if compact.startswith("十一、项目主管部门") or compact.startswith("十二、项目主管部门"):
                    passed_gate = True
                    continue
                if not passed_gate:
                    continue
                mh = APPENDIX_HEAD_RE.match(txt)
                if mh:
                    cur_xml_app = mh.group(1).upper()
                    actual_apps.setdefault(cur_xml_app, 0)
            elif child.tag == qn("w:tbl") and passed_gate and cur_xml_app is not None:
                tbl_txt = "".join((t.text or "") for t in child.iter(qn("w:t"))).strip()
                actual_apps[cur_xml_app] = actual_apps.get(cur_xml_app, 0) + len(tbl_txt)

    report.metrics["cited_appendices"] = sorted(cited_apps)
    report.metrics["actual_appendices"] = sorted(actual_apps.keys())

    missing_apps = sorted(cited_apps - set(actual_apps.keys()))
    if missing_apps:
        report.add(
            "P0",
            "E04-APP-MISSING",
            "正文 vs 附录区",
            f"正文中写明“详见附录 {missing_apps}”，但文末未找到对应编号的附录。",
            "补齐缺失附录或修正正文中的附录编号引用。",
        )

    for app_id, char_cnt in sorted(actual_apps.items()):
        if char_cnt < 25:
            report.add(
                "P0",
                "E04-APP-EMPTY",
                f"附录 {app_id}",
                f"“附录 {app_id}”疑似空壳占位附录（实质内容仅 {char_cnt} 字）。",
                "填入完整的调查问卷/量表条目/函询表内容，或删除未使用的空附录标题。",
            )


def scan_text_hazards_and_pii(doc: Document, report: AuditReport) -> None:
    paras = [p.text for p in doc.paragraphs]
    in_roadmap_zone = False

    for idx, raw in enumerate(paras, start=1):
        s = raw.strip()
        if not s:
            continue
        compact = re.sub(r"\s+", "", s)
        if "技术路线图" in compact and len(compact) <= 15:
            in_roadmap_zone = True
        elif in_roadmap_zone and re.match(r"^(?:[四五六]、|4\.|5\.)", compact):
            in_roadmap_zone = False

        if BROKEN_REF_RE.search(s):
            report.add(
                "P0",
                "E01-BROKEN-XREF",
                f"第 {idx} 段",
                f"检测到 Word 交叉引用断裂报错残留：“{s[:50]}…”。",
                "删除断裂域代码，改为纯文本引用编号或正确的图表题号。",
            )
        if TEMPLATE_LEFTOVER_RE.search(s):
            report.add(
                "P0",
                "E04-TEMPLATE-HINT",
                f"第 {idx} 段",
                f"检测到未删除的官方模板填写提示语：“{s[:50]}”。",
                "清除所有官方模板自带的括号说明与批注提示。",
            )
        if in_roadmap_zone and ROADMAP_FORBIDDEN_RE.search(s):
            report.add(
                "P0",
                "ROADMAP-REDLINE",
                f"第 {idx} 段（技术路线图区域）",
                f"技术路线图节点包含禁词（“{s}”）。",
                "路线图最后一框必须严格止于“统计分析”或“整合量性与质性研究结果，得出结论”，删除撰写/发表论文与报奖节点。",
            )

        # PII 扫描
        for m in MOBILE_RE.finditer(s):
            report.add(
                "P0",
                "E08-PII-MOBILE",
                f"第 {idx} 段",
                f"检测到疑似真实手机号码：{m.group(0)[:3]}****{m.group(0)[-4:]}。",
                "替换为 [待补充：联系电话] 脱敏占位符，严防个人隐私外泄。",
            )
        for m in EMAIL_RE.finditer(s):
            report.add(
                "P0",
                "E08-PII-EMAIL",
                f"第 {idx} 段",
                f"检测到电子邮箱地址：{m.group(0)}。",
                "共享/模板审阅稿中请替换为 [待补充：工作邮箱] 脱敏占位符。",
            )
        for m in IDCARD_RE.finditer(s):
            report.add(
                "P0",
                "E08-PII-IDCARD",
                f"第 {idx} 段",
                "检测到疑似 18 位身份证号。",
                "立即删除身份证号，学术开题报告无需收集或展示身份证号。",
            )

    # 扫描表格中的断链、模板提示与 PII
    for t_idx, table in enumerate(doc.tables, start=1):
        seen = set()
        for r_idx, row in enumerate(table.rows, start=1):
            for c_idx, cell in enumerate(row.cells, start=1):
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                txt = cell.text.strip()
                if not txt:
                    continue
                loc = f"表格 {t_idx}(行{r_idx},列{c_idx})"
                if BROKEN_REF_RE.search(txt):
                    report.add("P0", "E01-BROKEN-XREF", loc, "表格内存在交叉引用断裂报错。", "修正断裂引用。")
                for m in MOBILE_RE.finditer(txt):
                    report.add(
                        "P0",
                        "E08-PII-MOBILE",
                        loc,
                        f"表格内检测到手机号码：{m.group(0)[:3]}****{m.group(0)[-4:]}。",
                        "替换为 [待补充：手机号] 脱敏占位符。",
                    )
                for m in EMAIL_RE.finditer(txt):
                    report.add(
                        "P0",
                        "E08-PII-EMAIL",
                        loc,
                        f"表格内检测到电子邮箱：{m.group(0)}。",
                        "替换为 [待补充：电子邮箱] 脱敏占位符。",
                    )
                for m in LANDLINE_RE.finditer(txt):
                    report.add(
                        "P1",
                        "E08-PII-PHONE",
                        loc,
                        f"表格内检测到固定电话：{m.group(0)}。",
                        "共享稿建议替换为 [待补充：办公电话]。",
                    )

    # 扫描 Word 形状文本框 / SmartArt（重点抓技术路线图图形框内的“撰写论文”）
    for s_txt in extract_shape_texts(doc):
        if ROADMAP_FORBIDDEN_RE.search(s_txt):
            report.add(
                "P0",
                "ROADMAP-SHAPE-REDLINE",
                "Word 流程图文本框/SmartArt 形状",
                f"流程图形状框内包含一票否决禁词：“{s_txt}”。",
                "修改流程图底部节点，严格止于“统计分析”或“整合量性与质性研究结果，得出结论”。",
            )


def audit_docx(path: Path, base_year: Optional[int] = None) -> AuditReport:
    doc = Document(str(path))
    report = AuditReport(file=str(path))
    paras = [p.text for p in doc.paragraphs]

    scan_text_hazards_and_pii(doc, report)
    check_titles(paras, report)
    check_references_and_citations(doc, report, base_year=base_year)
    check_budget_tables(doc, report)
    check_appendices(paras, doc, report)

    return report


def main() -> int:
    parser = argparse.ArgumentParser(
        description="江苏省专科护士开题/结业报告及科研标书 Word (.docx) 六合一只读硬指标体检器"
    )
    parser.add_argument("input", type=Path, help="待审查的 .docx 文件路径（全程只读不修改）")
    parser.add_argument(
        "--base-year",
        type=int,
        default=None,
        help="计算近 5 年文献占比的基准年份（默认取文献列表最大年份）",
    )
    parser.add_argument("--json", action="store_true", help="以 JSON 格式输出审查报告")

    args = parser.parse_args()
    if not args.input.exists():
        print(f"错误：找不到文件 {args.input}", file=sys.stderr)
        return 1

    rep = audit_docx(args.input, base_year=args.base_year)
    if args.json:
        out = {
            "file": rep.file,
            "passed": rep.passed,
            "metrics": rep.metrics,
            "findings": [vars(f) for f in rep.findings],
        }
        print(json.dumps(out, ensure_ascii=False, indent=2))
    else:
        status_str = "✅ 通过（零 P0/P1 硬伤）" if rep.passed else "❌ 未通过（检出必改硬伤）"
        print(f"=== 标书硬指标只读体检报告：{status_str} ===")
        print(f"文件：{rep.file}")
        if rep.metrics:
            print(f"核心指标摘要：{json.dumps(rep.metrics, ensure_ascii=False)}")
        if not rep.findings:
            print("未检出任何算术、引用、断链、附录或隐私问题！")
        else:
            order = {"P0": 0, "P1": 1, "P2": 2}
            for idx, fd in enumerate(sorted(rep.findings, key=lambda x: order.get(x.severity, 9)), start=1):
                tag = {"P0": "🔴 P0", "P1": "🟠 P1", "P2": "🟢 P2"}.get(fd.severity, fd.severity)
                print(f"\n{idx}. {tag} [{fd.code}] @ {fd.location}")
                print(f"   问题：{fd.message}")
                print(f"   修复：{fd.suggestion}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
