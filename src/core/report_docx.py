"""生成带红色标重标记的 Word 文档。

读取 compare_documents() 产出的 CompareResult，将重复文本段落
用红色字体标记在原文档副本中，保存为新 .docx 文件。
"""

import copy
from pathlib import Path
from typing import List, Tuple

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import RGBColor

from src.core.dedup import CompareResult, merge_intervals


# ──────────────────────────────────────────────
# Run 拆分（底层 XML 操作）
# ──────────────────────────────────────────────

def _split_run_at(run_element, offset: int):
    """
    在 *offset* 处拆分一个 w:r 元素（offset 相对于该 Run 的文本）。
    返回新创建的（后半段）Run 元素，如无需拆分则返回 None。
    """
    t_elem = run_element.find(qn('w:t'))
    if t_elem is None:
        return None

    text = t_elem.text or ''
    if offset <= 0 or offset >= len(text):
        return None

    # 新建后半段 Run 元素
    new_run = OxmlElement('w:r')

    # 复制原有 Run 属性（rPr）
    rPr = run_element.find(qn('w:rPr'))
    if rPr is not None:
        new_rPr = copy.deepcopy(rPr)
        new_run.append(new_rPr)

    # 拆分文本：前半段留在原 Run，后半段放入新 Run
    t_elem.text = text[:offset]

    new_t = OxmlElement('w:t')
    new_t.text = text[offset:]
    new_run.append(new_t)

    # 将新 Run 插入到原 Run 之后
    run_element.addnext(new_run)
    return new_run


# ──────────────────────────────────────────────
# 段落内标红
# ──────────────────────────────────────────────

def _mark_paragraph_red(paragraph, intervals: List[Tuple[int, int]]):
    """
    将段落中指定字符区间的文字标红。
    *intervals* 为 [(start, end), ...] 以段落文本字符偏移计。
    通过拆分 Run 并设置 font.color.rgb = 0xFF0000 实现。
    """
    if not intervals or not paragraph.runs:
        return

    merged = merge_intervals(intervals)
    if not merged:
        return

    # 收集所有 Run 及字符区间
    run_info = []  # [(element, start_char, end_char), ...]
    pos = 0
    for r in paragraph.runs:
        text_len = len(r.text)
        run_info.append((r._element, pos, pos + text_len))
        pos += text_len

    total_len = pos
    if total_len == 0:
        return

    # 收集所有需要切分的字符位置（区间边界落在段落中间的）
    split_points = set()
    for start, end in merged:
        if 0 < start < total_len:
            split_points.add(start)
        if 0 < end < total_len:
            split_points.add(end)

    # 从大到小切分（避免前面的切分影响后面的位置）
    for split_pos in sorted(split_points, reverse=True):
        for run_elem, r_start, r_end in run_info:
            if r_start < split_pos < r_end:
                _split_run_at(run_elem, split_pos - r_start)
                break

    # 遍历所有 Run（已切分好），将覆盖区间的 Run 设红色
    pos = 0
    for r in paragraph.runs:
        text_len = len(r.text)
        if text_len > 0:
            for start, end in merged:
                overlap_start = max(pos, start)
                overlap_end = min(pos + text_len, end)
                if overlap_start < overlap_end:
                    r.font.color.rgb = RGBColor(0xFF, 0, 0)
                    break
        pos += text_len


# ──────────────────────────────────────────────
# 单个文档标重导出
# ──────────────────────────────────────────────

def _export_one_doc(
    docx_path: str,
    result: CompareResult,
    output_path: str,
    side: str,
) -> str:
    """
    打开 *docx_path*，将属于 *side*（"A" 或 "B"）的重复文本标红，
    保存到 *output_path*。
    """
    doc = Document(docx_path)
    para_map = result.para_map_a if side == "A" else result.para_map_b
    total_paras = len(doc.paragraphs)

    for match in result.paragraph_matches:
        para_index = match.a_index if side == "A" else match.b_index
        intervals = match.intervals_a if side == "A" else match.intervals_b

        if not intervals or para_index >= total_paras:
            continue

        paragraph = doc.paragraphs[para_index]
        _mark_paragraph_red(paragraph, intervals)

    doc.save(output_path)
    return output_path


# ──────────────────────────────────────────────
# 公开 API
# ──────────────────────────────────────────────

def export_marked_docx(
    result: CompareResult,
    output_path: str,
    side: str = "A",
) -> str:
    """从 CompareResult 生成标红 Word 文档并保存。

    依赖 result.docx_path_a / docx_path_b 找到源 .docx 文件，
    因此需在 compare_documents() 之后、clean_up_temp_docs() 之前调用。

    Args:
        result: compare_documents() 返回的结果
        output_path: 输出 .docx 路径
        side: "A" 或 "B"

    Returns:
        output_path（便于连带打印）
    """
    docx_path = result.docx_path_a if side == "A" else result.docx_path_b
    if not docx_path:
        raise ValueError(
            f"result.docx_path_{side.lower()} is empty. "
            "Call compare_documents() first and ensure docx paths are set."
        )
    return _export_one_doc(docx_path, result, output_path, side)


def build_docx_output_name(source_path: str, output_dir: str, side: str) -> str:
    """生成标红 Word 文档的文件名。

    Example: "项目方案.docx" → "项目方案_查重标注_A.docx"
    """
    stem = Path(source_path).stem
    return str(Path(output_dir) / f"{stem}_查重标注_{side}.docx")
