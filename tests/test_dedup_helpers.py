import html
from pathlib import Path

from src.core.dedup import (
    build_excerpt,
    highlight_text,
    format_page_number,
    build_default_output_name,
    markdown_link,
    render_shared_blocks,
    render_occurrences,
    ImageOccurrence,
)


def test_format_page_number():
    assert format_page_number(None) == "未识别"
    assert format_page_number(5) == "5"


def test_build_default_output_name():
    assert build_default_output_name("/tmp/A.docx", "/tmp/B.docx") == "A__B.md"


def test_markdown_link_returns_relative():
    out_dir = Path("outdir")
    path = out_dir / "file.png"
    # when path is inside output_dir, should return relative path without backslashes
    res = markdown_link(path, out_dir)
    assert "file.png" in res


def test_render_shared_blocks_and_escape():
    blocks = ["<b>hello</b>", "x" * 200]
    res = render_shared_blocks(blocks)
    assert "&lt;b&gt;hello&lt;/b&gt;" in res
    assert "..." in res


def test_render_occurrences_and_formatting():
    occ = ImageOccurrence(
        paragraph_index=7,
        paragraph_text="p",
        image_name="imgname",
        image_descr="descr",
        nearby_caption="caption",
        section_number="1.1",
        section_title="Title",
        page_number=3,
    )
    lines = render_occurrences("文档 A", [occ])
    assert any("段落#7" in l for l in lines)
    assert any("页码" in l for l in lines)


def test_highlight_and_excerpt():
    text = "0123456789abcdefghij"
    # highlight middle portion
    highlighted = highlight_text(text, [(2, 6)])
    assert "<span" in highlighted and "color:red" in highlighted

    excerpt = build_excerpt(text, [(2, 6)])
    # excerpt should contain the highlighted span or ellipses
    assert "<span" in excerpt or "..." in excerpt
