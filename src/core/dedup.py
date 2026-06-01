"""Core deduplication logic for DOCX files."""
import argparse
import hashlib
import html
import io
import re
from collections import defaultdict
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from pathlib import Path
from typing import Dict, Iterable, List, Sequence, Tuple

from docx import Document
from PIL import Image
import imagehash
try:
    from tqdm import tqdm
except Exception:
    class _DummyTqdm:
        def __init__(self, iterable=None, *args, **kwargs):
            self._iterable = iterable

        def __iter__(self):
            return iter(self._iterable or [])

        def __enter__(self):
            return self

        def __exit__(self, exc_type, exc, tb):
            return False

        def update(self, n=1):
            return None

        def set_description(self, *args, **kwargs):
            return None

    def tqdm(iterable=None, *args, **kwargs):
        return _DummyTqdm(iterable, *args, **kwargs)

try:
    import pythoncom
    import win32com.client
except ImportError:
    pythoncom = None
    win32com = None


# Constants
MIN_LEN = 8
MAX_TEXT_MATCHES = 200
MAX_IMG_MATCHES = 100
TOP_CANDIDATES_PER_PARAGRAPH = 8
COMMON_GRAM_LIMIT = 80
IMAGE_DISTANCE_THRESHOLD = 4
PARAGRAPH_SIMILARITY_THRESHOLD = 15.0
CONTEXT_CHARS = 40
MAX_EXCERPT_CHARS = 800
THUMBNAIL_SIZE = 360
WORD_PAGE_INFO = 3

FIGURE_LABEL_RE = re.compile(r"^(?:图|表|Figure|Fig\.?)\s*\d+", re.IGNORECASE)
HEADING_NUMBER_RE = re.compile(r"^\s*(\d+(?:\.\d+)*)\b")
HEADING_STYLE_RE = re.compile(r"(heading|标题)\s*([1-9])", re.IGNORECASE)


@dataclass
class ParagraphRecord:
    tag: str
    index: int
    text: str
    style: str
    section_number: str
    section_title: str
    page_number: int | None


@dataclass
class ParagraphMatch:
    a_index: int
    b_index: int
    similarity: float
    longest_block: int
    shared_blocks: List[str]
    intervals_a: List[Tuple[int, int]]
    intervals_b: List[Tuple[int, int]]


@dataclass
class ImageOccurrence:
    paragraph_index: int
    paragraph_text: str
    image_name: str
    image_descr: str
    nearby_caption: str
    section_number: str
    section_title: str
    page_number: int | None


@dataclass
class SectionContext:
    number: str
    title: str
    level: int


@dataclass
class ImageRecord:
    tag: str
    index: int
    rel_id: str
    blob: bytes
    md5: str
    phash: imagehash.ImageHash
    occurrences: List[ImageOccurrence] = field(default_factory=list)


@dataclass
class ImageMatch:
    a_index: int
    b_index: int
    distance: int
    exact_same: bool


@dataclass
class CompareResult:
    """Result of comparing two documents."""
    paragraph_matches: List[ParagraphMatch]
    image_matches: List[ImageMatch]
    para_map_a: Dict[int, ParagraphRecord]
    para_map_b: Dict[int, ParagraphRecord]
    image_map_a: Dict[int, ImageRecord]
    image_map_b: Dict[int, ImageRecord]
    image_thumbs: Dict[Tuple[int, int], Tuple[Path, Path]]
    page_mode_a: str
    page_mode_b: str
    docx_path_a: str = ""  # 实际用于打开的 .docx 路径（可能是临时转换路径）
    docx_path_b: str = ""  # 实际用于打开的 .docx 路径（可能是临时转换路径）
    _temp_docs: List[str] = field(default_factory=list)

    def clean_up_temp_docs(self) -> None:
        """Remove any temporary files created during conversion."""
        if not self._temp_docs:
            return
        from src.core.loader import clean_up
        clean_up(self._temp_docs)
        self._temp_docs.clear()


def normalize_text(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def extract_heading_level(style_name: str) -> int | None:
    if not style_name:
        return None
    match = HEADING_STYLE_RE.search(style_name)
    if match:
        return int(match.group(2))
    return None


def strip_heading_number(text: str) -> str:
    return HEADING_NUMBER_RE.sub("", text).strip()


def build_section_contexts(doc: Document) -> Dict[int, SectionContext | None]:
    contexts: Dict[int, SectionContext | None] = {}
    fallback_stack: List[int] = []
    current: SectionContext | None = None

    for idx, para in enumerate(doc.paragraphs):
        style_name = getattr(para.style, "name", "") or ""
        heading_level = extract_heading_level(style_name)

        if heading_level:
            heading_text = normalize_text(para.text)
            title = strip_heading_number(heading_text) or heading_text or "未命名章节"
            number = extract_heading_number(heading_text)

            while len(fallback_stack) < heading_level:
                fallback_stack.append(0)
            fallback_stack[heading_level - 1] += 1
            fallback_stack = fallback_stack[:heading_level]

            if not number:
                number = ".".join(str(item) for item in fallback_stack)

            current = SectionContext(number=number, title=title, level=heading_level)

        contexts[idx] = current

    return contexts


def extract_heading_number(text: str) -> str:
    match = HEADING_NUMBER_RE.match(text)
    if match:
        return match.group(1)
    return ""


def has_page_break_markers(para) -> bool:
    xml = para._element
    if getattr(para.paragraph_format, "page_break_before", None):
        return True
    if xml.xpath(".//*[local-name()='br' and @*[local-name()='type']='page']"):
        return True
    if xml.xpath(".//*[local-name()='lastRenderedPageBreak']"):
        return True
    return False


def count_page_break_markers(para) -> int:
    xml = para._element
    return len(xml.xpath(".//*[local-name()='br' and @*[local-name()='type']='page']")) + len(
        xml.xpath(".//*[local-name()='lastRenderedPageBreak']")
    )


def build_fallback_page_contexts(doc: Document) -> Dict[int, int | None]:
    contexts: Dict[int, int | None] = {}
    has_markers = any(has_page_break_markers(para) for para in doc.paragraphs)
    if not has_markers:
        for idx, _ in enumerate(doc.paragraphs):
            contexts[idx] = None
        return contexts

    page = 1
    for idx, para in enumerate(doc.paragraphs):
        if getattr(para.paragraph_format, "page_break_before", None):
            page += 1
        contexts[idx] = page
        page += count_page_break_markers(para)

    return contexts


def build_page_contexts(doc: Document, docx_path: str) -> Tuple[Dict[int, int | None], str]:
    """Try win32com (Word) page numbers first; fall back to XML marker detection.

    Returns (page_map, mode_string) where mode is "word", "fallback", or "none".
    """
    try:
        with WordPageResolver(docx_path) as resolver:
            indices = list(range(len(doc.paragraphs)))
            return resolver.resolve_many(indices), "word"
    except Exception:
        return build_fallback_page_contexts(doc), "fallback"


def resolve_page_numbers_for_indices(
    docx_path: str, paragraph_indices: Sequence[int]
) -> Tuple[Dict[int, int | None], str]:
    """Resolve page numbers only for specific paragraph indices.

    Returns (page_map, mode_string) where mode is "word" or "fallback".
    """
    if not paragraph_indices:
        return {}, "none"
    try:
        with WordPageResolver(docx_path) as resolver:
            return resolver.resolve_many(paragraph_indices), "word"
    except Exception:
        return {}, "fallback"


class WordPageResolver:
    def __init__(self, docx_path: str):
        if pythoncom is None or win32com is None:
            raise RuntimeError("pywin32 is not available")
        self.docx_path = str(Path(docx_path).resolve())
        self._word = None
        self._document = None
        self._opened = False
        self._cache: Dict[int, int | None] = {}

    def open(self) -> None:
        if self._opened:
            return
        pythoncom.CoInitialize()
        try:
            self._word = win32com.client.DispatchEx("Word.Application")
            self._word.Visible = False
            self._word.DisplayAlerts = 0
            self._document = self._word.Documents.Open(
                self.docx_path,
                ReadOnly=True,
                AddToRecentFiles=False,
                Visible=False,
            )
            self._document.Repaginate()
            self._opened = True
        except Exception:
            self.close()
            raise

    def resolve(self, paragraph_index: int) -> int | None:
        if paragraph_index in self._cache:
            return self._cache[paragraph_index]
        if not self._opened:
            self.open()
        try:
            value = self._document.Paragraphs.Item(paragraph_index + 1).Range.Information(WORD_PAGE_INFO)
            page_number = int(value) if value else None
        except Exception:
            page_number = None
        self._cache[paragraph_index] = page_number
        return page_number

    def resolve_many(self, paragraph_indices: Sequence[int]) -> Dict[int, int | None]:
        result: Dict[int, int | None] = {}
        for idx in sorted(set(paragraph_indices)):
            result[idx] = self.resolve(idx)
        return result

    def close(self) -> None:
        if self._document is not None:
            try:
                self._document.Close(False)
            except Exception:
                pass
            self._document = None
        if self._word is not None:
            try:
                self._word.Quit()
            except Exception:
                pass
            self._word = None
        if self._opened and pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
        self._opened = False

    def __enter__(self):
        self.open()
        return self

    def __exit__(self, exc_type, exc, tb):
        self.close()


def extract_paragraphs(
    doc: Document,
    tag: str,
    section_map: Dict[int, SectionContext | None],
    page_map: Dict[int, int | None] | None = None,
) -> List[ParagraphRecord]:
    results: List[ParagraphRecord] = []
    for idx, para in enumerate(doc.paragraphs):
        text = normalize_text(para.text)
        if not text:
            continue
        section = section_map.get(idx)
        results.append(
            ParagraphRecord(
                tag=tag,
                index=idx,
                text=text,
                style=getattr(para.style, "name", "") or "",
                section_number=section.number if section else "",
                section_title=section.title if section else "",
                page_number=page_map.get(idx) if page_map else None,
            )
        )
    return results


def build_ngram_presence(paragraphs: Sequence[ParagraphRecord], min_len: int) -> Dict[str, List[int]]:
    gram_map: Dict[str, List[int]] = defaultdict(list)
    for para in paragraphs:
        if len(para.text) < min_len:
            continue
        grams = {para.text[i:i + min_len] for i in range(len(para.text) - min_len + 1)}
        for gram in grams:
            gram_map[gram].append(para.index)
    return gram_map


def collect_candidate_pairs(
    paragraphs_a: Sequence[ParagraphRecord],
    paragraphs_b: Sequence[ParagraphRecord],
    min_len: int,
) -> Dict[Tuple[int, int], int]:
    gram_map_a = build_ngram_presence(paragraphs_a, min_len)
    gram_map_b = build_ngram_presence(paragraphs_b, min_len)

    pair_scores: Dict[Tuple[int, int], int] = defaultdict(int)
    for gram in set(gram_map_a) & set(gram_map_b):
        if len(gram_map_a[gram]) > COMMON_GRAM_LIMIT or len(gram_map_b[gram]) > COMMON_GRAM_LIMIT:
            continue
        for a_idx in gram_map_a[gram]:
            for b_idx in gram_map_b[gram]:
                pair_scores[(a_idx, b_idx)] += 1

    top_by_a: Dict[int, List[Tuple[int, int]]] = defaultdict(list)
    for (a_idx, b_idx), score in pair_scores.items():
        top_by_a[a_idx].append((b_idx, score))

    filtered_pairs: Dict[Tuple[int, int], int] = {}
    for a_idx, pairs in top_by_a.items():
        pairs.sort(key=lambda item: item[1], reverse=True)
        for b_idx, score in pairs[:TOP_CANDIDATES_PER_PARAGRAPH]:
            filtered_pairs[(a_idx, b_idx)] = score

    return filtered_pairs


def merge_intervals(intervals: Iterable[Tuple[int, int]]) -> List[Tuple[int, int]]:
    ordered = sorted((start, end) for start, end in intervals if end > start)
    if not ordered:
        return []

    merged = [ordered[0]]
    for start, end in ordered[1:]:
        last_start, last_end = merged[-1]
        if start <= last_end:
            merged[-1] = (last_start, max(last_end, end))
        else:
            merged.append((start, end))
    return merged


def dedupe_strings(chunks: Sequence[str], limit: int = 6) -> List[str]:
    seen = set()
    unique: List[str] = []
    for chunk in sorted(chunks, key=len, reverse=True):
        value = chunk.strip()
        if not value or value in seen:
            continue
        seen.add(value)
        unique.append(value)
        if len(unique) >= limit:
            break
    return unique


def build_highlight_intervals(
    matcher: SequenceMatcher,
    min_len: int,
) -> Tuple[List[Tuple[int, int]], List[Tuple[int, int]], List[str], int]:
    intervals_a: List[Tuple[int, int]] = []
    intervals_b: List[Tuple[int, int]] = []
    shared_blocks: List[str] = []
    longest = 0

    for block in matcher.get_matching_blocks():
        if block.size < min_len:
            continue
        longest = max(longest, block.size)
        intervals_a.append((block.a, block.a + block.size))
        intervals_b.append((block.b, block.b + block.size))
        shared_blocks.append(matcher.a[block.a:block.a + block.size])

    return (
        merge_intervals(intervals_a),
        merge_intervals(intervals_b),
        dedupe_strings(shared_blocks),
        longest,
    )


def find_paragraph_matches(
    paragraphs_a: Sequence[ParagraphRecord],
    paragraphs_b: Sequence[ParagraphRecord],
    min_len: int,
    similarity_threshold: float,
) -> List[ParagraphMatch]:
    paragraph_map_a = {para.index: para for para in paragraphs_a}
    paragraph_map_b = {para.index: para for para in paragraphs_b}

    candidate_pairs = collect_candidate_pairs(paragraphs_a, paragraphs_b, min_len)
    results: List[ParagraphMatch] = []

    for (a_idx, b_idx), _score in tqdm(candidate_pairs.items(), desc="Comparing paragraphs"):
        para_a = paragraph_map_a[a_idx]
        para_b = paragraph_map_b[b_idx]

        matcher = SequenceMatcher(None, para_a.text, para_b.text, autojunk=False)
        similarity = round(matcher.ratio() * 100, 2)
        intervals_a, intervals_b, shared_blocks, longest = build_highlight_intervals(matcher, min_len)

        if not intervals_a or longest < min_len or similarity < similarity_threshold:
            continue

        results.append(
            ParagraphMatch(
                a_index=a_idx,
                b_index=b_idx,
                similarity=similarity,
                longest_block=longest,
                shared_blocks=shared_blocks,
                intervals_a=intervals_a,
                intervals_b=intervals_b,
            )
        )

    results.sort(key=lambda item: (item.similarity, item.longest_block), reverse=True)
    return results[:MAX_TEXT_MATCHES]


def extract_docpr_meta(paragraph, rel_id: str) -> Tuple[str, str]:
    image_name = ""
    image_descr = ""
    drawings = paragraph._element.xpath(
        f".//*[local-name()='blip' and @*[local-name()='embed']='{rel_id}']/ancestor::*[local-name()='drawing']"
    )
    for drawing in drawings:
        doc_pr_list = drawing.xpath(".//*[local-name()='docPr']")
        for doc_pr in doc_pr_list:
            name = doc_pr.get("name", "").strip()
            descr = doc_pr.get("descr", "").strip()
            if name and not image_name:
                image_name = name
            if descr and not image_descr:
                image_descr = descr
            if image_name and image_descr:
                return image_name, image_descr
    return image_name, image_descr


def guess_nearby_caption(paragraphs, center_idx: int) -> str:
    current_text = normalize_text(paragraphs[center_idx].text)
    if current_text:
        return current_text

    for offset in (1, -1, 2, -2):
        target = center_idx + offset
        if target < 0 or target >= len(paragraphs):
            continue
        text = normalize_text(paragraphs[target].text)
        if not text:
            continue
        if FIGURE_LABEL_RE.match(text) or abs(offset) == 1:
            return text
    return ""


def find_occurrences_for_rel(
    doc: Document,
    rel_id: str,
    section_map: Dict[int, SectionContext | None],
    page_map: Dict[int, int | None] | None = None,
) -> List[ImageOccurrence]:
    occurrences: List[ImageOccurrence] = []
    for idx, para in enumerate(doc.paragraphs):
        if rel_id not in para._element.xml:
            continue
        image_name, image_descr = extract_docpr_meta(para, rel_id)
        section = section_map.get(idx)
        occurrences.append(
            ImageOccurrence(
                paragraph_index=idx,
                paragraph_text=normalize_text(para.text),
                image_name=image_name,
                image_descr=image_descr,
                nearby_caption=guess_nearby_caption(doc.paragraphs, idx),
                section_number=section.number if section else "",
                section_title=section.title if section else "",
                page_number=page_map.get(idx) if page_map else None,
            )
        )
    return occurrences


def extract_images(
    doc: Document,
    tag: str,
    section_map: Dict[int, SectionContext | None],
    page_map: Dict[int, int | None] | None = None,
) -> List[ImageRecord]:
    results: List[ImageRecord] = []
    image_idx = 0

    for rel_id, rel in doc.part.rels.items():
        target_ref = getattr(rel, "target_ref", "")
        if "image" not in target_ref:
            continue

        img_bytes = rel.target_part.blob
        md5_value = hashlib.md5(img_bytes).hexdigest()
        occurrences = find_occurrences_for_rel(doc, rel_id, section_map, page_map)

        try:
            with Image.open(io.BytesIO(img_bytes)) as image:
                image = image.convert("RGB")
                phash_value = imagehash.phash(image)
        except Exception:
            continue

        results.append(
            ImageRecord(
                tag=tag,
                index=image_idx,
                rel_id=rel_id,
                blob=img_bytes,
                md5=md5_value,
                phash=phash_value,
                occurrences=occurrences,
            )
        )
        image_idx += 1

    return results


def find_image_matches(
    images_a: Sequence[ImageRecord],
    images_b: Sequence[ImageRecord],
    max_matches: int = MAX_IMG_MATCHES,
) -> List[ImageMatch]:
    results: List[ImageMatch] = []
    seen_pairs = set()

    for image_a in tqdm(images_a, desc="Comparing images"):
        for image_b in images_b:
            if (image_a.index, image_b.index) in seen_pairs:
                continue
            exact_same = image_a.md5 == image_b.md5
            distance = image_a.phash - image_b.phash
            if exact_same or distance <= IMAGE_DISTANCE_THRESHOLD:
                results.append(
                    ImageMatch(
                        a_index=image_a.index,
                        b_index=image_b.index,
                        distance=distance,
                        exact_same=exact_same,
                    )
                )
                seen_pairs.add((image_a.index, image_b.index))

    results.sort(key=lambda item: (not item.exact_same, item.distance, item.a_index, item.b_index))
    return results[:max_matches]


def thumbnail_name(pair_index: int, side: str, image: ImageRecord, ext: str = "png") -> str:
    safe_rel = re.sub(r"[^A-Za-z0-9_-]+", "_", image.rel_id or "rel")
    return f"dup_{pair_index:03d}_{side}_{image.tag}{image.index:03d}_{safe_rel}.{ext}"


def save_thumbnail(image_bytes: bytes, output_path: Path, size: int = THUMBNAIL_SIZE) -> None:
    with Image.open(io.BytesIO(image_bytes)) as image:
        image = image.convert("RGB")
        image.thumbnail((size, size))
        image.save(output_path, format="PNG", optimize=True)


def export_duplicate_thumbnails(
    image_matches: Sequence[ImageMatch],
    image_map_a: Dict[int, ImageRecord],
    image_map_b: Dict[int, ImageRecord],
    output_md: str,
) -> Tuple[Path, Dict[Tuple[int, int], Tuple[Path, Path]]]:
    output_path = Path(output_md)
    thumb_dir = output_path.parent / f"{output_path.stem}_thumbnails"
    thumb_dir.mkdir(parents=True, exist_ok=True)

    exported: Dict[Tuple[int, int], Tuple[Path, Path]] = {}
    for pair_index, match in enumerate(image_matches, start=1):
        image_a = image_map_a[match.a_index]
        image_b = image_map_b[match.b_index]

        a_path = thumb_dir / thumbnail_name(pair_index, "A", image_a)
        b_path = thumb_dir / thumbnail_name(pair_index, "B", image_b)
        save_thumbnail(image_a.blob, a_path)
        save_thumbnail(image_b.blob, b_path)
        exported[(match.a_index, match.b_index)] = (a_path, b_path)

    return thumb_dir, exported


def collect_page_targets(
    paragraph_matches: Sequence[ParagraphMatch],
    images: Sequence[ImageRecord],
) -> List[int]:
    targets = set()
    for match in paragraph_matches:
        targets.add(match.a_index)
        targets.add(match.b_index)
    for image in images:
        for occurrence in image.occurrences:
            targets.add(occurrence.paragraph_index)
    return sorted(targets)


def apply_page_numbers(
    paragraphs: Dict[int, ParagraphRecord],
    page_map: Dict[int, int | None],
) -> None:
    for idx, page_number in page_map.items():
        if idx in paragraphs:
            paragraphs[idx].page_number = page_number


def apply_page_numbers_to_occurrences(
    images: Sequence[ImageRecord],
    page_map: Dict[int, int | None],
) -> None:
    for image in images:
        for occurrence in image.occurrences:
            if occurrence.paragraph_index in page_map:
                occurrence.page_number = page_map[occurrence.paragraph_index]


def compare_documents(
    source_a: str,
    source_b: str,
    min_len: int = MIN_LEN,
    similarity_threshold: float = PARAGRAPH_SIMILARITY_THRESHOLD,
) -> CompareResult:
    """Compare two documents (.docx / .doc / .pdf) and return structured results.

    Non-.docx files are converted to temporary .docx internally.
    The caller should call **clean_up_temp_docs()** on the returned result
    when done, unless ``autoclean=True``.
    """
    from src.core.loader import convert_to_docx, clean_up

    docx_a = convert_to_docx(source_a)
    docx_b = convert_to_docx(source_b)
    _temp_docs = [p for p in (docx_a, docx_b) if p != source_a and p != source_b]

    doc_a = Document(docx_a)
    doc_b = Document(docx_b)

    section_map_a = build_section_contexts(doc_a)
    section_map_b = build_section_contexts(doc_b)
    paragraphs_a = extract_paragraphs(doc_a, "A", section_map_a)
    paragraphs_b = extract_paragraphs(doc_b, "B", section_map_b)
    para_map_a = {para.index: para for para in paragraphs_a}
    para_map_b = {para.index: para for para in paragraphs_b}

    paragraph_matches = find_paragraph_matches(paragraphs_a, paragraphs_b, min_len, similarity_threshold)

    images_a = extract_images(doc_a, "A", section_map_a)
    images_b = extract_images(doc_b, "B", section_map_b)
    image_map_a = {image.index: image for image in images_a}
    image_map_b = {image.index: image for image in images_b}

    image_matches = find_image_matches(images_a, images_b)

    page_targets_a = collect_page_targets(paragraph_matches, [image_map_a[m.a_index] for m in image_matches])
    page_targets_b = collect_page_targets(paragraph_matches, [image_map_b[m.b_index] for m in image_matches])

    page_mode_a = "fallback"
    page_mode_b = "fallback"

    if page_targets_a:
        try:
            with WordPageResolver(docx_a) as resolver_a:
                page_map_a = resolver_a.resolve_many(page_targets_a)
                apply_page_numbers(para_map_a, page_map_a)
                apply_page_numbers_to_occurrences(images_a, page_map_a)
                page_mode_a = "word"
        except Exception:
            fallback_a = build_fallback_page_contexts(doc_a)
            page_map_a = {idx: fallback_a.get(idx) for idx in page_targets_a}
            apply_page_numbers(para_map_a, page_map_a)
            apply_page_numbers_to_occurrences(images_a, page_map_a)
    else:
        page_mode_a = "none"

    if page_targets_b:
        try:
            with WordPageResolver(docx_b) as resolver_b:
                page_map_b = resolver_b.resolve_many(page_targets_b)
                apply_page_numbers(para_map_b, page_map_b)
                apply_page_numbers_to_occurrences(images_b, page_map_b)
                page_mode_b = "word"
        except Exception:
            fallback_b = build_fallback_page_contexts(doc_b)
            page_map_b = {idx: fallback_b.get(idx) for idx in page_targets_b}
            apply_page_numbers(para_map_b, page_map_b)
            apply_page_numbers_to_occurrences(images_b, page_map_b)
    else:
        page_mode_b = "none"

    return CompareResult(
        paragraph_matches=paragraph_matches,
        image_matches=image_matches,
        para_map_a=para_map_a,
        para_map_b=para_map_b,
        image_map_a=image_map_a,
        image_map_b=image_map_b,
        image_thumbs={},
        page_mode_a=page_mode_a,
        page_mode_b=page_mode_b,
        docx_path_a=docx_a,
        docx_path_b=docx_b,
        _temp_docs=_temp_docs,
    )


# --- Helper functions for report generation (used by CLI/GUI) ---

def format_page_number(page: int | None) -> str:
    if page is None:
        return "未识别"
    return str(page)


def build_default_output_name(doc_a: str, doc_b: str) -> str:
    name_a = Path(doc_a).stem
    name_b = Path(doc_b).stem
    return f"{name_a}__{name_b}.md"


def markdown_link(path: Path, output_dir: Path) -> str:
    try:
        rel = Path(path).relative_to(output_dir)
        return str(rel).replace('\\', '/')
    except Exception:
        return Path(path).name


def render_shared_blocks(shared_blocks: List[str]) -> str:
    if not shared_blocks:
        return "无"
    parts = []
    for block in shared_blocks:
        text = block.strip()
        if len(text) > 120:
            text = text[:117] + "..."
        parts.append(f"{html.escape(text)}")
    return "; ".join(parts)


def render_occurrences(prefix: str, occurrences: List[ImageOccurrence]) -> List[str]:
    lines: List[str] = []
    for occ in occurrences:
        caption = occ.nearby_caption or occ.image_name or occ.image_descr or ""
        lines.append(
            f"- {prefix} 出现: 段落#{occ.paragraph_index} | 标题: `{html.escape(caption) or '无'}` | 章节: `{occ.section_number or '未识别'}` | 页码: `{format_page_number(occ.page_number)}`"
        )
    return lines


def highlight_text(text: str, intervals: List[Tuple[int, int]]) -> str:
    if not intervals:
        return html.escape(text)
    merged = merge_intervals(intervals)
    out_parts: List[str] = []
    last = 0
    for start, end in merged:
        if start > last:
            out_parts.append(html.escape(text[last:start]))
        out_parts.append(f"<span style=\"color:red\">{html.escape(text[start:end])}</span>")
        last = end
    if last < len(text):
        out_parts.append(html.escape(text[last:]))
    return "".join(out_parts)


def build_excerpt(text: str, intervals: List[Tuple[int, int]]) -> str:
    if not text:
        return ""
    if not intervals:
        s = html.escape(text[:MAX_EXCERPT_CHARS])
        if len(text) > MAX_EXCERPT_CHARS:
            s += "..."
        return s

    merged = merge_intervals(intervals)
    snippets: List[str] = []
    for start, end in merged:
        s = max(0, start - CONTEXT_CHARS)
        e = min(len(text), end + CONTEXT_CHARS)
        relative_interval = [(start - s, end - s)]
        snippet = text[s:e]
        highlighted = highlight_text(snippet, relative_interval)
        if s > 0:
            highlighted = "..." + highlighted
        if e < len(text):
            highlighted = highlighted + "..."
        snippets.append(highlighted)

    return " <br/> ".join(snippets)
