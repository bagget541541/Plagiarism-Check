"""CLI entry point for dedup tool."""
import argparse
import json
import sys
from pathlib import Path

from src.core.dedup import (
    MIN_LEN,
    PARAGRAPH_SIMILARITY_THRESHOLD,
    CompareResult,
    compare_documents,
    export_duplicate_thumbnails,
    build_excerpt,
    build_default_output_name,
    format_page_number,
    render_shared_blocks,
    render_occurrences,
    highlight_text,
    merge_intervals,
    markdown_link,
)
from src.core.report_docx import export_marked_docx, build_docx_output_name
from typing import List, Sequence, Tuple
import html


def generate_markdown(result: CompareResult, docx_a: str, docx_b: str, min_len: int, output_md: str) -> str:
    """Generate Markdown report from CompareResult."""
    output_dir = Path(output_md).parent
    doc_name_a = Path(docx_a).name
    doc_name_b = Path(docx_b).name
    lines: List[str] = []
    lines.append("# 文档查重报告")
    lines.append("")
    lines.append(f"- 文档 A: `{doc_name_a}`")
    lines.append(f"- 文档 B: `{doc_name_b}`")
    lines.append(f"- 完整路径 A: `{docx_a}`")
    lines.append(f"- 完整路径 B: `{docx_b}`")
    lines.append(f"- 重复判定: 连续重复片段 >= {min_len} 字")
    lines.append(f"- 页码模式 A: `{result.page_mode_a}`")
    lines.append(f"- 页码模式 B: `{result.page_mode_b}`")
    lines.append(f"- 段落结果数: {len(result.paragraph_matches)}")
    lines.append(f"- 图片结果数: {len(result.image_matches)}")
    lines.append("")

    lines.append("## 文本重复段落")
    lines.append("")
    if not result.paragraph_matches:
        lines.append("未发现满足条件的重复段落。")
        lines.append("")
    else:
        for idx, match in enumerate(result.paragraph_matches, start=1):
            para_a = result.para_map_a[match.a_index]
            para_b = result.para_map_b[match.b_index]
            lines.append(
                f"### {idx}. 段落 A#{match.a_index} vs B#{match.b_index} | 相似度 {match.similarity:.2f}% | 最长重复 {match.longest_block} 字"
            )
            lines.append("")
            lines.append(f"- A 段落样式: `{para_a.style or 'Normal'}`")
            lines.append(f"- B 段落样式: `{para_b.style or 'Normal'}`")
            lines.append(f"- A 章节号: `{para_a.section_number or '未识别'}` | 章节名称: `{para_a.section_title or '未识别'}`")
            lines.append(f"- B 章节号: `{para_b.section_number or '未识别'}` | 章节名称: `{para_b.section_title or '未识别'}`")
            lines.append(f"- A 页码: `{format_page_number(para_a.page_number)}`")
            lines.append(f"- B 页码: `{format_page_number(para_b.page_number)}`")
            lines.append(f"- 主要重复片段: {render_shared_blocks(match.shared_blocks)}")
            lines.append("")
            lines.append("**文档 A 标红片段**")
            lines.append("")
            lines.append(build_excerpt(para_a.text, match.intervals_a))
            lines.append("")
            lines.append("**文档 B 标红片段**")
            lines.append("")
            lines.append(build_excerpt(para_b.text, match.intervals_b))
            lines.append("")

    lines.append("## 重复图片")
    lines.append("")
    if not result.image_matches:
        lines.append("未发现满足条件的重复图片。")
        lines.append("")
    else:
        for idx, match in enumerate(result.image_matches, start=1):
            image_a = result.image_map_a[match.a_index]
            image_b = result.image_map_b[match.b_index]
            status = "完全相同" if match.exact_same else f"近似重复（pHash 距离 {match.distance}）"
            lines.append(f"### {idx}. 图片 A#{match.a_index} vs B#{match.b_index} | {status}")
            lines.append("")
            first_a = image_a.occurrences[0] if image_a.occurrences else None
            first_b = image_b.occurrences[0] if image_b.occurrences else None
            lines.append(f"- A 章节号: `{first_a.section_number if first_a else '未识别'}`")
            lines.append(f"- A 章节名称: `{first_a.section_title if first_a else '未识别'}`")
            lines.append(f"- A 页码: `{format_page_number(first_a.page_number if first_a else None)}`")
            lines.append(f"- B 章节号: `{first_b.section_number if first_b else '未识别'}`")
            lines.append(f"- B 章节名称: `{first_b.section_title if first_b else '未识别'}`")
            lines.append(f"- B 页码: `{format_page_number(first_b.page_number if first_b else None)}`")

            thumb_a, thumb_b = result.image_thumbs.get((match.a_index, match.b_index), (None, None))
            if thumb_a and thumb_b:
                lines.append(f"- 缩略图 A: [{thumb_a.name}]({markdown_link(thumb_a, output_dir)})")
                lines.append(f"- 缩略图 B: [{thumb_b.name}]({markdown_link(thumb_b, output_dir)})")

            lines.extend(render_occurrences("文档 A", image_a.occurrences))
            lines.append("")
            lines.extend(render_occurrences("文档 B", image_b.occurrences))
            lines.append("")

    lines.append("## 说明")
    lines.append("")
    lines.append("- Markdown 中的红字通过 HTML `span` 实现，建议用支持 HTML 的 Markdown 查看器打开。")
    lines.append("- 段落相似度基于 `difflib.SequenceMatcher`，用于快速比较段落整体相似程度。")
    lines.append("- 图片缩略图会导出到与 Markdown 同目录的 `*_thumbnails` 文件夹中。")
    lines.append("- 图片位置来自段落内引用关系；如果图片位于页眉、页脚、文本框或浮动对象中，位置可能无法完全定位。")
    lines.append("")

    return "\n".join(lines)


def generate_json(result: CompareResult, docx_a: str, docx_b: str) -> dict:
    """Generate JSON output from CompareResult."""
    return {
        "doc_a": docx_a,
        "doc_b": docx_b,
        "paragraph_matches": [
            {
                "a_index": m.a_index,
                "b_index": m.b_index,
                "similarity": m.similarity,
                "longest_block": m.longest_block,
                "shared_blocks": m.shared_blocks,
            }
            for m in result.paragraph_matches
        ],
        "image_matches": [
            {
                "a_index": m.a_index,
                "b_index": m.b_index,
                "distance": m.distance,
                "exact_same": m.exact_same,
            }
            for m in result.image_matches
        ],
        "page_mode_a": result.page_mode_a,
        "page_mode_b": result.page_mode_b,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Compare two documents and output a duplicate report.")
    parser.add_argument("docA", help="文档 A 路径（支持 .docx / .doc / .pdf）")
    parser.add_argument("docB", help="文档 B 路径（支持 .docx / .doc / .pdf）")
    parser.add_argument("-o", "--output", default="", help="output markdown path")
    parser.add_argument("--min-len", type=int, default=MIN_LEN, help="minimum repeated block length")
    parser.add_argument(
        "--similarity-threshold",
        type=float,
        default=PARAGRAPH_SIMILARITY_THRESHOLD,
        help="minimum paragraph similarity percentage",
    )
    parser.add_argument("--json", action="store_true", help="output JSON instead of Markdown")
    parser.add_argument("--json-output", default="", help="JSON output path")
    parser.add_argument("--html", action="store_true", help="output HTML report instead of Markdown")
    parser.add_argument('--word-output', choices=['a', 'b', 'both'], default='both', help='生成标红 Word 的目标文档（a/b/both，默认 both）')

    args = parser.parse_args()
    output_base = args.output or build_default_output_name(args.docA, args.docB)
    output_html_path = output_base.replace(".md", ".html") if args.html else ""
    output_path = output_base if not args.html else output_html_path

    print(f"Comparing: {args.docA} vs {args.docB}")
    result = compare_documents(args.docA, args.docB, args.min_len, args.similarity_threshold)
    try:

        if args.html:
            # No thumbnail file export needed — images are inlined as base64
            result.image_thumbs = {}
            print("Generating HTML report...")
            from src.core.report_html import generate_html
            html_content = generate_html(result, args.docA, args.docB, args.min_len, output_html_path)
            with open(output_html_path, "w", encoding="utf-8") as f:
                f.write(html_content)
            print(f"HTML output: {output_html_path}")
            thumb_dir = ""
        else:
            # Export thumbnails for Markdown mode
            print("Exporting duplicate thumbnails...")
            thumb_dir, image_thumbs = export_duplicate_thumbnails(
                result.image_matches, result.image_map_a, result.image_map_b, output_base
            )
            result.image_thumbs = image_thumbs

            if args.json:
                json_data = generate_json(result, args.docA, args.docB)
                json_output = args.json_output or output_base.replace(".md", ".json")
                with open(json_output, "w", encoding="utf-8") as f:
                    json.dump(json_data, f, ensure_ascii=False, indent=2)
                print(f"JSON output: {json_output}")
            else:
                print("Generating Markdown report...")
                markdown = generate_markdown(result, args.docA, args.docB, args.min_len, output_base)
                with open(output_base, "w", encoding="utf-8") as file:
                    file.write(markdown)
                print(f"Markdown output: {output_base}")

        # Export marked DOCX
        output_dir = Path(output_html_path if args.html else output_base).parent
        if args.word_output in ('a', 'both'):
            word_a = build_docx_output_name(args.docA, output_dir, 'A')
            export_marked_docx(result, word_a, 'A')
            print(f"标红 Word A: {word_a}")
        if args.word_output in ('b', 'both'):
            word_b = build_docx_output_name(args.docB, output_dir, 'B')
            export_marked_docx(result, word_b, 'B')
            print(f"标红 Word B: {word_b}")

        print(f"Thumbnails: {thumb_dir}")
        print(f"Page mode A: {result.page_mode_a}")
        print(f"Page mode B: {result.page_mode_b}")
        print(f"Text matches: {len(result.paragraph_matches)}")
        print(f"Image matches: {len(result.image_matches)}")
        print("Done.")
    finally:
        result.clean_up_temp_docs()


if __name__ == "__main__":
    main()
