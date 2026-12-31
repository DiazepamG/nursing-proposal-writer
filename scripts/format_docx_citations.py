#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
format_docx_citations.py — Word (.docx) 参考文献角标自动上标化、连号合并与只读体检工具

功能（遵循 GB/T 7714-2015 与江苏省专科护士开题/结业报告及科研标书排版规范）：
1. 自动将正文中未设上标（平排）的顺序编码引文角标（如 [1]、[2,4]、[3-6]）设为 Times New Roman 右上标；
2. 支持跨 XML Run 断裂角标识别（如 Word 因编辑历史把 "["、"1,2"、"]" 拆成多个 Run 的情形）；
3. 自动将全角方括号/逗号/波浪号（如 ［1，2，3］、[3～5]）规范为英文半角，并将连续 ≥3 个序号自动合并为短横线范围（[1,2,3] -> [1-3]）；
4. 自动纠正误标在句末/分句末标点外侧的角标（如 "……严重后果。[4,5]" -> "……严重后果[4,5]。" 并设上标）；
5. 严格遵守 GB/T 7714-2015 平排例外：紧跟在“文献”后充当句子主宾成分时（如“详见文献[12]”“与文献[4-6]一致”“参照文献[3]和[5]”）保持平排不上标；
6. 严格保护豁免区与富格式：自动跳过“参考文献”著录列表段、跳过 4 位年份（如 [2024]）、跳过 [J]/[D]/[EB/OL] 文献标识、[M(P25,P75)] 统计符号及 [待补充：XXX] 占位符；完整保留段落内原有的加粗/斜体、OMML 原生数学公式（<m:oMath>）、超链接与图片，绝不破坏段落 XML 结构；
7. 支持 --check-only 只读审查（QC）模式：不修改原文件，输出角标漏上标、连号未合并、标点外置等精确位置清单。

用法：
  # 1. 只读体检（QC 模式，不改原稿）：
  python scripts/format_docx_citations.py input.docx --check-only

  # 2. 自动修复并另存为新文件（推荐）：
  python scripts/format_docx_citations.py input.docx -o output.docx

  # 3. 原地自动修复覆写：
  python scripts/format_docx_citations.py input.docx --in-place
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import List, Optional, Tuple

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


W_R = qn("w:r")
W_RPR = qn("w:rPr")
W_T = qn("w:t")
W_VERT_ALIGN = qn("w:vertAlign")
W_RFINTS = qn("w:rFonts")
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# 匹配候选数字方括号（支持半角/全角方括号，内部仅含数字及逗号/顿号/连字符/波浪号/空格）
CANDIDATE_BRACKET_RE = re.compile(
    r"([\[［])\s*(\d+(?:\s*[-–—~～,，、]\s*\d+)*)\s*([\]］])"
)

# 参考文献著录条目起始特征：行首 [1] 或 ［1］ 后跟作者/题名
REF_ENTRY_START_RE = re.compile(r"^\s*[\[［]\s*\d+\s*[\]］]\s*\S+")

# 参考文献章节标题特征
REF_HEADING_RE = re.compile(r"^(?:[0-9一二三四五六七八九十]+[、.\s]*)?参考文献\s*$")

# 下一大章标题特征（用于退出参考文献区块）
NEXT_SECTION_HEADING_RE = re.compile(
    r"^(?:[二三四五六七八九十]+、|第[二三四五六七八九十]+部分|附录)"
)

# GB/T 7714-2015 平排不上标前缀：仅当紧跟“文献”作句子主宾成分时（如“详见文献[12]”“文献[3]和[5]”）保持平排；
# 绝不误拦“量表[12]”“模式[14]”“列线图[20]”等正常右上标引文！
FLAT_CONTEXT_RE = re.compile(
    r"文献\s*(?:[\[\d\-,，\]\s]*[和与及、]\s*)?$"
)


@dataclass
class CitationIssue:
    location: str
    issue_type: str
    original: str
    suggested: str
    snippet: str


@dataclass
class ProcessStats:
    total_citations: int = 0
    already_superscript: int = 0
    converted_to_superscript: int = 0
    kept_flat_by_gbt7714: int = 0
    normalized_text_format: int = 0
    moved_before_punct: int = 0
    issues: List[CitationIssue] = field(default_factory=list)


def parse_and_format_numbers(inner: str, max_ref: int = 500) -> Optional[str]:
    """
    解析方括号内的编号字符串，校验是否全部落在 1..max_ref 范围内（排除 [2024] 等年份），
    并按 GB/T 7714 合并连续 ≥3 个序号为 [a-b]，2 个相邻序号为 [a,b]。
    若包含超界数字或非法区间则返回 None（视为非文献角标，原样保留）。
    """
    normalized = (
        inner.replace("，", ",")
        .replace("、", ",")
        .replace("–", "-")
        .replace("—", "-")
        .replace("~", "-")
        .replace("～", "-")
    )
    nums: List[int] = []
    for part in normalized.split(","):
        part = part.strip()
        if not part:
            return None
        if "-" in part:
            bounds = [b.strip() for b in part.split("-")]
            if len(bounds) != 2 or not bounds[0].isdigit() or not bounds[1].isdigit():
                return None
            start, end = int(bounds[0]), int(bounds[1])
            if start < 1 or end > max_ref or start > end or (end - start) > 100:
                return None
            nums.extend(range(start, end + 1))
        else:
            if not part.isdigit():
                return None
            val = int(part)
            if val < 1 or val > max_ref:
                return None
            nums.append(val)

    if not nums:
        return None

    # 去重并升序排列
    unique_nums = sorted(set(nums))
    ranges: List[str] = []
    i = 0
    n = len(unique_nums)
    while i < n:
        j = i
        while j + 1 < n and unique_nums[j + 1] == unique_nums[j] + 1:
            j += 1
        length = j - i + 1
        if length >= 3:
            ranges.append(f"{unique_nums[i]}-{unique_nums[j]}")
        elif length == 2:
            ranges.append(f"{unique_nums[i]},{unique_nums[j]}")
        else:
            ranges.append(str(unique_nums[i]))
        i = j + 1

    return "[" + ",".join(ranges) + "]"


def is_plain_text_run(elem) -> bool:
    """判断 <w:r> 是否为纯文本 Run（不含图片、公式、域代码、换行制表符等特殊子节点）。"""
    if elem.tag != W_R:
        return False
    for child in elem:
        if child.tag not in (W_RPR, W_T):
            return False
    return True


def get_run_is_superscript(r_elem) -> bool:
    rpr = r_elem.find(W_RPR)
    if rpr is None:
        return False
    va = rpr.find(W_VERT_ALIGN)
    if va is None:
        return False
    return va.get(qn("w:val")) == "superscript"


def make_run_element(
    text: str,
    template_rpr: Optional[OxmlElement],
    superscript: Optional[bool] = None,
    force_tnr: bool = False,
) -> OxmlElement:
    """基于原样式克隆创建新的 <w:r>，按需设置右上标与 Times New Roman 字体。"""
    new_r = OxmlElement("w:r")
    if template_rpr is not None:
        rpr = copy.deepcopy(template_rpr)
    else:
        rpr = OxmlElement("w:rPr")

    if superscript is not None:
        existing_va = rpr.find(W_VERT_ALIGN)
        if superscript:
            if existing_va is None:
                existing_va = OxmlElement("w:vertAlign")
                rpr.append(existing_va)
            existing_va.set(qn("w:val"), "superscript")
        else:
            if existing_va is not None:
                rpr.remove(existing_va)

    if force_tnr:
        rfonts = rpr.find(W_RFINTS)
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.insert(0, rfonts)
        rfonts.set(qn("w:ascii"), "Times New Roman")
        rfonts.set(qn("w:hAnsi"), "Times New Roman")

    if len(rpr) > 0:
        new_r.append(rpr)

    t = OxmlElement("w:t")
    if text.startswith(" ") or text.endswith(" "):
        t.set(XML_SPACE, "preserve")
    t.text = text
    new_r.append(t)
    return new_r


def process_plain_run_group(
    p_elem,
    run_elems: List[OxmlElement],
    location_label: str,
    stats: ProcessStats,
    max_ref: int = 500,
    fix_punct_order: bool = True,
    check_only: bool = False,
) -> None:
    """对同一段落内一段连续的纯文本 <w:r> 序列执行跨 Run 角标识别、体检与无损重构。"""
    char_rpr: List[Optional[OxmlElement]] = []
    char_sup: List[bool] = []
    chars: List[str] = []

    for r in run_elems:
        rpr = r.find(W_RPR)
        is_sup = get_run_is_superscript(r)
        t_text = "".join((t.text or "") for t in r.findall(W_T))
        for ch in t_text:
            chars.append(ch)
            char_rpr.append(rpr)
            char_sup.append(is_sup)

    full_text = "".join(chars)
    if not full_text or ("[" not in full_text and "［" not in full_text):
        return

    # 第一步：定位所有合法引文角标区间
    matches = []
    for m in CANDIDATE_BRACKET_RE.finditer(full_text):
        formatted = parse_and_format_numbers(m.group(2), max_ref=max_ref)
        if formatted is None:
            continue
        matches.append((m.start(), m.end(), m.group(0), formatted))

    if not matches:
        return

    # 构建输出片段列表: List[Tuple[text, template_rpr, Optional[superscript], force_tnr]]
    segments: List[Tuple[str, Optional[OxmlElement], Optional[bool], bool]] = []
    cursor = 0

    for start, end, raw_token, std_token in matches:
        stats.total_citations += 1
        token_rpr = char_rpr[start]
        was_all_sup = all(char_sup[k] for k in range(start, end))

        # 检查是否紧跟在句号/逗号/分号外侧（如 "……严重后果。[4,5]"）
        prefix_text = full_text[cursor:start]
        punct_moved = False
        trailing_punct = ""

        # 判断角标前的语义上下文（若隔着句末标点，看标点前是否紧跟“文献”等词）
        context_before = full_text[:start]
        punct_match = re.search(r"([。，；])([ \t]*)$", prefix_text)
        if fix_punct_order and punct_match:
            context_before_punct = full_text[: cursor + punct_match.start()]
            if not FLAT_CONTEXT_RE.search(context_before_punct):
                punct_moved = True
                trailing_punct = punct_match.group(1)
                # 截去 prefix_text 末尾的标点与空格，准备移到角标之后
                cut_len = len(punct_match.group(0))
                prefix_end_idx = start - cut_len
            else:
                prefix_end_idx = start
        else:
            prefix_end_idx = start

        is_flat_exception = bool(FLAT_CONTEXT_RE.search(context_before))
        target_sup = False if is_flat_exception else True

        # 记录统计与 QC 问题
        snippet_start = max(0, start - 14)
        snippet_end = min(len(full_text), end + 10)
        snippet = full_text[snippet_start:snippet_end].strip()

        if is_flat_exception:
            stats.kept_flat_by_gbt7714 += 1
            if was_all_sup:
                stats.issues.append(
                    CitationIssue(
                        location=location_label,
                        issue_type="GB/T 7714 平排例外误设上标",
                        original=raw_token,
                        suggested=f"{std_token}（平排）",
                        snippet=snippet,
                    )
                )
        else:
            if was_all_sup:
                stats.already_superscript += 1
            else:
                stats.converted_to_superscript += 1
                stats.issues.append(
                    CitationIssue(
                        location=location_label,
                        issue_type="引文角标未设右上标",
                        original=raw_token,
                        suggested=f"^{std_token}（右上标）",
                        snippet=snippet,
                    )
                )

        if raw_token != std_token:
            stats.normalized_text_format += 1
            stats.issues.append(
                CitationIssue(
                    location=location_label,
                    issue_type="角标括号/连号格式不规范",
                    original=raw_token,
                    suggested=std_token,
                    snippet=snippet,
                )
            )

        if punct_moved:
            stats.moved_before_punct += 1
            stats.issues.append(
                CitationIssue(
                    location=location_label,
                    issue_type="角标误置于句末标点外侧",
                    original=f"{trailing_punct}{raw_token}",
                    suggested=f"^{std_token}{trailing_punct}",
                    snippet=snippet,
                )
            )

        if check_only:
            cursor = end
            continue

        # 追加角标之前的普通字符（按原有逐字符样式聚合）
        _append_original_range(segments, chars, char_rpr, cursor, prefix_end_idx)

        # 追加规范化后的角标 Run
        segments.append((std_token, token_rpr, target_sup, True))

        # 若发生了标点前移，把标点补在角标后面（沿用标点原本的非上标样式）
        if punct_moved:
            punct_orig_idx = prefix_end_idx
            punct_rpr = char_rpr[punct_orig_idx]
            segments.append((trailing_punct, punct_rpr, False, False))

        cursor = end

    if check_only:
        return

    # 追加剩余尾部字符
    _append_original_range(segments, chars, char_rpr, cursor, len(chars))

    # 将新生成的 <w:r> 序列原位替换旧 run_elems（绝不影响段落内其它非文本节点如 OMML 公式）
    insert_pos = list(p_elem).index(run_elems[0])
    for old_r in run_elems:
        p_elem.remove(old_r)
    offset = 0
    for seg_text, seg_rpr, seg_sup, seg_tnr in segments:
        if not seg_text:
            continue
        new_r = make_run_element(seg_text, seg_rpr, superscript=seg_sup, force_tnr=seg_tnr)
        p_elem.insert(insert_pos + offset, new_r)
        offset += 1


def _append_original_range(
    segments: List[Tuple[str, Optional[OxmlElement], Optional[bool], bool]],
    chars: List[str],
    char_rpr: List[Optional[OxmlElement]],
    start_idx: int,
    end_idx: int,
) -> None:
    """将原文本区间 [start_idx, end_idx) 按相同 rPr 合并为最少数量的 Run 片段。"""
    if start_idx >= end_idx:
        return
    cur_chars = [chars[start_idx]]
    cur_rpr = char_rpr[start_idx]
    for k in range(start_idx + 1, end_idx):
        if char_rpr[k] is cur_rpr:
            cur_chars.append(chars[k])
        else:
            segments.append(("".join(cur_chars), cur_rpr, None, False))
            cur_chars = [chars[k]]
            cur_rpr = char_rpr[k]
    segments.append(("".join(cur_chars), cur_rpr, None, False))


def process_paragraph_element(
    p_elem,
    location_label: str,
    stats: ProcessStats,
    max_ref: int,
    fix_punct_order: bool,
    check_only: bool,
) -> None:
    """按非文本节点边界切分段落内的连续纯文本 Run 组并逐组处理。"""
    current_group: List[OxmlElement] = []
    for child in list(p_elem):
        if is_plain_text_run(child):
            current_group.append(child)
        else:
            if current_group:
                process_plain_run_group(
                    p_elem,
                    current_group,
                    location_label,
                    stats,
                    max_ref=max_ref,
                    fix_punct_order=fix_punct_order,
                    check_only=check_only,
                )
                current_group = []
    if current_group:
        process_plain_run_group(
            p_elem,
            current_group,
            location_label,
            stats,
            max_ref=max_ref,
            fix_punct_order=fix_punct_order,
            check_only=check_only,
        )


def process_docx(
    input_path: Path,
    output_path: Optional[Path] = None,
    max_ref: int = 500,
    fix_punct_order: bool = True,
    include_tables: bool = True,
    check_only: bool = False,
) -> ProcessStats:
    doc = Document(str(input_path))
    stats = ProcessStats()

    in_ref_section = False
    for p_idx, para in enumerate(doc.paragraphs, start=1):
        stripped = para.text.strip()
        if not stripped:
            continue
        compact = re.sub(r"\s+", "", stripped)

        if REF_HEADING_RE.match(compact):
            in_ref_section = True
            continue
        if in_ref_section:
            if NEXT_SECTION_HEADING_RE.match(compact) and not REF_ENTRY_START_RE.match(stripped):
                in_ref_section = False
            else:
                continue

        # 即使未匹配到“参考文献”标题，只要行首明显是参考文献著录条目（如 "[1] 张三..."），也跳过
        if REF_ENTRY_START_RE.match(stripped):
            continue

        process_paragraph_element(
            para._p,
            location_label=f"正文第 {p_idx} 段",
            stats=stats,
            max_ref=max_ref,
            fix_punct_order=fix_punct_order,
            check_only=check_only,
        )

    if include_tables:
        for t_idx, table in enumerate(doc.tables, start=1):
            seen_cells = set()
            for r_idx, row in enumerate(table.rows, start=1):
                for c_idx, cell in enumerate(row.cells, start=1):
                    if cell._tc in seen_cells:
                        continue
                    seen_cells.add(cell._tc)
                    for cp_idx, para in enumerate(cell.paragraphs, start=1):
                        stripped = para.text.strip()
                        if not stripped or REF_ENTRY_START_RE.match(stripped):
                            continue
                        process_paragraph_element(
                            para._p,
                            location_label=f"表格 {t_idx} (行{r_idx},列{c_idx})",
                            stats=stats,
                            max_ref=max_ref,
                            fix_punct_order=fix_punct_order,
                            check_only=check_only,
                        )

    if not check_only and output_path is not None:
        doc.save(str(output_path))

    return stats


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Word (.docx) 标书/开题报告参考文献角标自动上标修复与只读体检工具"
    )
    parser.add_argument("input", type=Path, help="输入 .docx 文件路径")
    parser.add_argument("-o", "--output", type=Path, help="输出修复后的 .docx 文件路径")
    parser.add_argument("--in-place", action="store_true", help="直接原地覆写输入文件")
    parser.add_argument(
        "--check-only",
        action="store_true",
        help="只读审查（QC）模式：不修改文件，输出未上标及格式问题报告",
    )
    parser.add_argument(
        "--max-ref",
        type=int,
        default=500,
        help="最大合法参考文献序号上限（默认 500，用于自动过滤 [2024] 等年份）",
    )
    parser.add_argument(
        "--keep-punct-order",
        action="store_true",
        help="关闭句末标点外置角标自动前移（默认开启自动前移）",
    )
    parser.add_argument(
        "--skip-tables",
        action="store_true",
        help="跳过表格内单元格的文献角标处理",
    )
    parser.add_argument("--json", action="store_true", help="以 JSON 格式输出报告")

    args = parser.parse_args()
    if not args.input.exists():
        print(f"错误：找不到输入文件 {args.input}", file=sys.stderr)
        return 1

    if not args.check_only and not args.in_place and args.output is None:
        print("错误：非 --check-only 模式下必须指定 -o/--output 或 --in-place", file=sys.stderr)
        return 1

    target_out = args.input if args.in_place else args.output
    stats = process_docx(
        input_path=args.input,
        output_path=target_out,
        max_ref=args.max_ref,
        fix_punct_order=not args.keep_punct_order,
        include_tables=not args.skip_tables,
        check_only=args.check_only,
    )

    report = {
        "mode": "check-only (只读体检)" if args.check_only else "apply (自动修复)",
        "input": str(args.input),
        "output": None if args.check_only else str(target_out),
        "summary": {
            "total_citations": stats.total_citations,
            "already_superscript": stats.already_superscript,
            "converted_to_superscript": stats.converted_to_superscript,
            "kept_flat_by_gbt7714": stats.kept_flat_by_gbt7714,
            "normalized_text_format": stats.normalized_text_format,
            "moved_before_punct": stats.moved_before_punct,
            "issue_count": len(stats.issues),
        },
        "issues": [vars(i) for i in stats.issues],
    }

    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(f"=== 引文角标处理报告 ({report['mode']}) ===")
        print(f"- 检测正文/表格引文角标总数：{stats.total_citations}")
        print(f"- 原已正确右上标：{stats.already_superscript}")
        print(
            f"- {'待转为右上标' if args.check_only else '已自动转为右上标'}：{stats.converted_to_superscript}"
        )
        print(f"- GB/T 7714 平排例外保留（如“文献[X]”）：{stats.kept_flat_by_gbt7714}")
        print(f"- 连号合并/全半角规范化：{stats.normalized_text_format}")
        print(f"- 句末标点外置前移纠正：{stats.moved_before_punct}")
        if stats.issues:
            print("\n明细清单（前 25 条）：")
            for idx, iss in enumerate(stats.issues[:25], start=1):
                print(
                    f"  {idx}. [{iss.location}] {iss.issue_type}: "
                    f"'{iss.original}' -> '{iss.suggested}' | 语境: …{iss.snippet}…"
                )
        if not args.check_only and target_out:
            print(f"\n已保存修复后文档：{target_out}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
