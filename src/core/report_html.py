"""HTML report generator for dedup results.

Produces a self-contained .html file with:
- Inline CSS (no external dependencies)
- Inline base64 thumbnails (no external image files)
- <mark> highlighting for repeated text
- Client-side search via vanilla JS
- Collapsible match groups, table of contents
"""

import base64
import html as html_mod
import io
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from PIL import Image

from .dedup import (
    CompareResult,
    ImageMatch,
    ImageRecord,
    ParagraphMatch,
    build_excerpt,
    format_page_number,
    render_occurrences,
    render_shared_blocks,
)


# ---------------------------------------------------------------------------
# CSS
# ---------------------------------------------------------------------------

def _css() -> str:
    return """\
:root {
  --bg: #fafafa;
  --card-bg: #fff;
  --text: #222;
  --text-muted: #666;
  --border: #ddd;
  --accent: #1a73e8;
  --accent-light: #e8f0fe;
  --highlight: #ff6b6b;
  --highlight-bg: #fff5f5;
  --tag-same: #e6ffe6;
  --tag-sim: #fffbe6;
  --tag-border: #ccc;
}
@media (prefers-color-scheme: dark) {
  :root {
    --bg: #1e1e1e;
    --card-bg: #2d2d2d;
    --text: #e0e0e0;
    --text-muted: #999;
    --border: #444;
    --accent: #64b5f6;
    --accent-light: #1a3a5c;
    --highlight: #ff8a8a;
    --highlight-bg: #3d2020;
    --tag-same: #1a3a1a;
    --tag-sim: #3a3a1a;
    --tag-border: #555;
  }
}
* { box-sizing: border-box; margin: 0; padding: 0; }
body {
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Noto Sans SC", sans-serif;
  background: var(--bg);
  color: var(--text);
  line-height: 1.7;
  padding: 24px;
  max-width: 1100px;
  margin: 0 auto;
}
h1 { font-size: 1.6rem; margin-bottom: 8px; }
h2 { font-size: 1.2rem; margin: 24px 0 12px; border-bottom: 2px solid var(--accent); padding-bottom: 4px; }
h3 { font-size: 1rem; margin: 16px 0 8px; }
a { color: var(--accent); text-decoration: none; }
a:hover { text-decoration: underline; }

.meta { color: var(--text-muted); font-size: 0.9rem; margin-bottom: 16px; }
.meta span { display: inline-block; margin-right: 16px; }

/* Search */
.search-box { margin: 12px 0; display: flex; gap: 8px; align-items: center; }
.search-box input {
  flex: 1; max-width: 320px; padding: 6px 10px; border: 1px solid var(--border);
  border-radius: 4px; background: var(--card-bg); color: var(--text); font-size: 0.9rem;
}
.search-box input:focus { outline: none; border-color: var(--accent); box-shadow: 0 0 0 2px var(--accent-light); }
.search-box .count { font-size: 0.85rem; color: var(--text-muted); }

/* Cards */
.card {
  background: var(--card-bg);
  border: 1px solid var(--border);
  border-radius: 8px;
  margin: 12px 0;
  overflow: hidden;
}
.card-header {
  padding: 10px 14px;
  cursor: pointer;
  display: flex;
  justify-content: space-between;
  align-items: center;
  user-select: none;
}
.card-header:hover { background: var(--accent-light); }
.card-header .toggle { font-size: 0.8rem; color: var(--text-muted); }
.card-body { padding: 14px; border-top: 1px solid var(--border); display: block; }
.card-body.hidden { display: none; }

/* Tags */
.tag {
  display: inline-block;
  font-size: 0.78rem;
  padding: 1px 8px;
  border-radius: 10px;
  border: 1px solid var(--tag-border);
  margin-left: 6px;
}
.tag-exact { background: var(--tag-same); }
.tag-sim { background: var(--tag-sim); }

/* Section / page info */
.info-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 4px 18px; font-size: 0.88rem; margin: 6px 0; }
.info-grid .label { color: var(--text-muted); }

/* Highlighted text */
.highlight-block {
  background: var(--highlight-bg);
  border-left: 3px solid var(--highlight);
  padding: 8px 12px;
  margin: 6px 0;
  border-radius: 0 4px 4px 0;
  font-size: 0.92rem;
  line-height: 1.8;
  white-space: pre-wrap;
  word-break: break-word;
}
.highlight-block mark {
  background: var(--highlight);
  color: #fff;
  padding: 0 3px;
  border-radius: 2px;
}

/* Shared blocks */
.shared-blocks { font-size: 0.9rem; margin: 6px 0; }
.shared-blocks code {
  background: var(--accent-light);
  padding: 1px 6px;
  border-radius: 3px;
  font-size: 0.85rem;
}

/* Image grid */
.img-grid { display: flex; gap: 12px; flex-wrap: wrap; margin: 8px 0; }
.img-card { text-align: center; max-width: 220px; }
.img-card img { max-width: 100%; border-radius: 4px; border: 1px solid var(--border); }
.img-card .img-label { font-size: 0.82rem; color: var(--text-muted); margin-top: 3px; }

/* Occurrence list */
.occ-list { font-size: 0.88rem; margin: 4px 0; padding-left: 16px; }
.occ-list li { margin: 2px 0; }

/* No-results */
.no-result { color: var(--text-muted); font-style: italic; margin: 8px 0; }

/* Responsive */
@media (max-width: 640px) {
  body { padding: 12px; }
  .info-grid { grid-template-columns: 1fr; }
  .img-grid { flex-direction: column; align-items: center; }
}
"""


# ---------------------------------------------------------------------------
# Thumbnail encoding
# ---------------------------------------------------------------------------

def _encode_thumbnail(image_bytes: bytes, size: int = 180) -> str:
    """Resize image to thumbnail and return base64 data URI."""
    try:
        with Image.open(io.BytesIO(image_bytes)) as img:
            img = img.convert("RGB")
            img.thumbnail((size, size), Image.LANCZOS)
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            b64 = base64.b64encode(buf.getvalue()).decode("ascii")
            return f"data:image/png;base64,{b64}"
    except Exception:
        return ""


# ---------------------------------------------------------------------------
# JavaScript
# ---------------------------------------------------------------------------

def _js() -> str:
    return """\
<script>
(function() {
  // Toggle card body
  document.querySelectorAll('.card-header').forEach(function(hdr) {
    hdr.addEventListener('click', function() {
      var body = this.nextElementSibling;
      if (body && body.classList.contains('card-body')) {
        body.classList.toggle('hidden');
        var t = this.querySelector('.toggle');
        if (t) t.textContent = body.classList.contains('hidden') ? '\\u25b6' : '\\u25bc';
      }
    });
  });

  // Search
  var searchInput = document.getElementById('search-input');
  var searchCount = document.getElementById('search-count');
  if (searchInput) {
    searchInput.addEventListener('input', function() {
      var q = this.value.trim().toLowerCase();
      var cards = document.querySelectorAll('.card');
      var matchCount = 0;
      cards.forEach(function(card) {
        var body = card.querySelector('.card-body');
        var header = card.querySelector('.card-header');
        if (!q) {
          card.style.display = '';
          if (body) body.classList.remove('hidden');
          matchCount++;
          return;
        }
        var text = card.textContent.toLowerCase();
        if (text.indexOf(q) !== -1) {
          card.style.display = '';
          if (body) body.classList.remove('hidden');
          matchCount++;
          // Scroll match into view if needed
        } else {
          card.style.display = 'none';
        }
      });
      if (searchCount) searchCount.textContent = q ? '\\u5339\\u914d' + matchCount + '\\u6761' : '';
    });
  }

  // Open all / collapse all
  document.querySelectorAll('.toggle-all').forEach(function(btn) {
    btn.addEventListener('click', function() {
      var show = this.getAttribute('data-action') === 'expand';
      document.querySelectorAll('.card-body').forEach(function(b) {
        if (show) b.classList.remove('hidden');
        else b.classList.add('hidden');
      });
      document.querySelectorAll('.toggle').forEach(function(t) {
        t.textContent = show ? '\\u25bc' : '\\u25b6';
      });
    });
  });
})();
</script>
"""


# ---------------------------------------------------------------------------
# Builders
# ---------------------------------------------------------------------------

def _render_image_match_html(
    idx: int,
    match: ImageMatch,
    img_a: ImageRecord,
    img_b: ImageRecord,
    thumbs: Dict[Tuple[int, int], Tuple[Optional[Path], Optional[Path]]],
    image_map_a: Dict[int, ImageRecord],
    image_map_b: Dict[int, ImageRecord],
) -> str:
    status = "完全相同" if match.exact_same else f"近似重复（pHash 距离 {match.distance}）"
    tag_class = "tag-exact" if match.exact_same else "tag-sim"
    lines = [f'<div class="card">']
    lines.append(
        f'<div class="card-header">'
        f'<span><strong>图片 #{idx}</strong> — '
        f'A#{match.a_index} vs B#{match.b_index} <span class="tag {tag_class}">{html_mod.escape(status)}</span></span>'
        f'<span class="toggle">▼</span></div>'
    )
    lines.append('<div class="card-body">')

    # Thumbnails
    thumb_key = (match.a_index, match.b_index)
    t_a, t_b = thumbs.get(thumb_key, (None, None))

    lines.append('<div class="img-grid">')
    # doc A
    data_a = _encode_thumbnail(img_a.blob)
    if data_a:
        lines.append(f'<div class="img-card">'
                      f'<img src="{data_a}" alt="A#{match.a_index}" loading="lazy">'
                      f'<div class="img-label">文档 A #{match.a_index}</div></div>')
    # doc B
    data_b = _encode_thumbnail(img_b.blob)
    if data_b:
        lines.append(f'<div class="img-card">'
                      f'<img src="{data_b}" alt="B#{match.b_index}" loading="lazy">'
                      f'<div class="img-label">文档 B #{match.b_index}</div></div>')
    lines.append('</div>')

    # Occurrences
    occ_a = render_occurrences("文档 A", img_a.occurrences)
    occ_b = render_occurrences("文档 B", img_b.occurrences)
    if occ_a or occ_b:
        lines.append('<div style="margin-top:8px;">')
        for line in occ_a + occ_b:
            lines.append(f'<div class="occ-list">{html_mod.escape(line)}</div>')
        lines.append('</div>')

    lines.append('</div></div>')
    return "\n".join(lines)


def _render_text_match_html(idx: int, match: ParagraphMatch, result: CompareResult) -> str:
    para_a = result.para_map_a[match.a_index]
    para_b = result.para_map_b[match.b_index]

    lines = [f'<div class="card">']
    lines.append(
        f'<div class="card-header">'
        f'<span><strong>段落 #{idx}</strong> — '
        f'A#{match.a_index} vs B#{match.b_index} '
        f'| 相似度 {match.similarity:.2f}% '
        f'| 最长重复 {match.longest_block} 字</span>'
        f'<span class="toggle">▼</span></div>'
    )
    lines.append('<div class="card-body">')

    # Info grid
    lines.append('<div class="info-grid">')
    lines.append(f'<div><span class="label">A 样式:</span> {html_mod.escape(para_a.style or "Normal")}</div>')
    lines.append(f'<div><span class="label">B 样式:</span> {html_mod.escape(para_b.style or "Normal")}</div>')
    if para_a.section_number or para_a.section_title:
        lines.append(f'<div><span class="label">A 章节:</span> {html_mod.escape(para_a.section_number or "")} {html_mod.escape(para_a.section_title or "")}</div>')
    if para_b.section_number or para_b.section_title:
        lines.append(f'<div><span class="label">B 章节:</span> {html_mod.escape(para_b.section_number or "")} {html_mod.escape(para_b.section_title or "")}</div>')
    lines.append(f'<div><span class="label">A 页码:</span> {html_mod.escape(format_page_number(para_a.page_number))}</div>')
    lines.append(f'<div><span class="label">B 页码:</span> {html_mod.escape(format_page_number(para_b.page_number))}</div>')
    lines.append('</div>')

    # Shared blocks
    shared = render_shared_blocks(match.shared_blocks)
    if shared:
        lines.append(f'<div class="shared-blocks">主要重复: {html_mod.escape(shared)}</div>')

    # Highlight blocks
    excerpt_a = build_excerpt(para_a.text, match.intervals_a)
    excerpt_b = build_excerpt(para_b.text, match.intervals_b)
    lines.append(f'<div class="highlight-block"><strong>文档 A 标红:</strong><br>{excerpt_a}</div>')
    lines.append(f'<div class="highlight-block"><strong>文档 B 标红:</strong><br>{excerpt_b}</div>')

    lines.append('</div></div>')
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def generate_html(
    result: CompareResult,
    docx_a: str,
    docx_b: str,
    min_len: int,
    output_html: str = "",
) -> str:
    """Generate a self-contained HTML report from CompareResult.

    Returns the HTML string. Thumbnails are inlined as base64 so no
    external thumbnail files are needed.
    """
    doc_name_a = Path(docx_a).name
    doc_name_b = Path(docx_b).name

    parts: List[str] = []
    parts.append("<!DOCTYPE html>")
    parts.append('<html lang="zh-CN">')
    parts.append("<head>")
    parts.append('<meta charset="utf-8">')
    parts.append('<meta name="viewport" content="width=device-width,initial-scale=1">')
    parts.append("<title>文档查重报告</title>")
    parts.append(f"<style>{_css()}</style>")
    parts.append("</head>")
    parts.append("<body>")

    # Header
    parts.append("<h1>文档查重报告</h1>")
    parts.append(f'<div class="meta">')
    parts.append(f'<span>文档 A: <strong>{html_mod.escape(doc_name_a)}</strong></span>')
    parts.append(f'<span>文档 B: <strong>{html_mod.escape(doc_name_b)}</strong></span>')
    parts.append(f'<span>重复阈值: &ge; {min_len} 字</span>')
    parts.append(f'<span>段落匹配: {len(result.paragraph_matches)}</span>')
    parts.append(f'<span>图片匹配: {len(result.image_matches)}</span>')
    parts.append(f'<span>页码模式 A: {html_mod.escape(result.page_mode_a)}</span>')
    parts.append(f'<span>页码模式 B: {html_mod.escape(result.page_mode_b)}</span>')
    parts.append("</div>")

    # Search + toggle
    parts.append('<div class="search-box">')
    parts.append('<input id="search-input" type="text" placeholder="搜索匹配内容...">')
    parts.append('<span id="search-count" class="count"></span>')
    parts.append('<button class="toggle-all" data-action="expand" style="margin-left:auto;padding:4px 10px;cursor:pointer;border:1px solid var(--border);border-radius:4px;background:var(--card-bg);color:var(--text);">全部展开</button>')
    parts.append('<button class="toggle-all" data-action="collapse" style="padding:4px 10px;cursor:pointer;border:1px solid var(--border);border-radius:4px;background:var(--card-bg);color:var(--text);">全部折叠</button>')
    parts.append("</div>")

    # ── Text matches ──
    parts.append("<h2>📝 文本重复段落</h2>")
    if not result.paragraph_matches:
        parts.append('<div class="no-result">未发现满足条件的重复段落。</div>')
    else:
        for idx, match in enumerate(result.paragraph_matches, start=1):
            parts.append(_render_text_match_html(idx, match, result))

    # ── Image matches ──
    parts.append("<h2>🖼️ 重复图片</h2>")
    if not result.image_matches:
        parts.append('<div class="no-result">未发现满足条件的重复图片。</div>')
    else:
        for idx, match in enumerate(result.image_matches, start=1):
            img_a = result.image_map_a[match.a_index]
            img_b = result.image_map_b[match.b_index]
            parts.append(_render_image_match_html(
                idx, match, img_a, img_b,
                result.image_thumbs or {},
                result.image_map_a, result.image_map_b,
            ))

    # Footer
    parts.append("<hr style='margin:32px 0 12px;border:none;border-top:1px solid var(--border);'>")
    parts.append(f'<div class="meta" style="text-align:center;">由 DOCX 查重工具生成 · {__import__("datetime").datetime.now().strftime("%Y-%m-%d %H:%M")}</div>')

    parts.append(_js())
    parts.append("</body></html>")
    return "\n".join(parts)
