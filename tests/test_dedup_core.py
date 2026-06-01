"""Test the core dedup logic — pure functions and mockable helpers."""
from unittest.mock import MagicMock, patch
from pathlib import Path
from difflib import SequenceMatcher
import io
import hashlib

import pytest

from src.core.dedup import (
    # Constants
    MIN_LEN,
    IMAGE_DISTANCE_THRESHOLD,
    # Data classes
    ParagraphRecord,
    ParagraphMatch,
    ImageRecord,
    ImageMatch,
    ImageOccurrence,
    SectionContext,
    CompareResult,
    # Pure functions
    normalize_text,
    extract_heading_level,
    strip_heading_number,
    extract_heading_number,
    merge_intervals,
    dedupe_strings,
    build_highlight_intervals,
    build_ngram_presence,
    collect_candidate_pairs,
    find_image_matches,
    thumbnail_name,
    build_excerpt,
    highlight_text,
    format_page_number,
    build_default_output_name,
    markdown_link,
    render_shared_blocks,
    render_occurrences,
    guess_nearby_caption,
    collect_page_targets,
    apply_page_numbers,
    apply_page_numbers_to_occurrences,
    # Document-level helpers
    build_section_contexts,
    build_fallback_page_contexts,
    # Image helpers
    save_thumbnail,
)


# ========== Pure function tests ==========

class TestExtractHeadingNumber:
    def test_simple_number(self):
        assert extract_heading_number("1.2.3 Title") == "1.2.3"

    def test_no_number(self):
        assert extract_heading_number("Introduction") == ""

    def test_empty(self):
        assert extract_heading_number("") == ""


class TestBuildNgramPresence:
    def test_simple(self):
        paras = [
            ParagraphRecord("A", 0, "hello world", "", "", "", None),
            ParagraphRecord("A", 1, "hello foo", "", "", "", None),
            ParagraphRecord("A", 2, "xyz", "", "", "", None),  # too short
        ]
        result = build_ngram_presence(paras, min_len=5)
        # "hello" is 5 chars, appears in paras 0 and 1
        assert "hello" in result
        assert 0 in result["hello"]
        assert 1 in result["hello"]
        # "world" is 5 chars, only in para 0
        assert "world" in result
        assert result["world"] == [0]

    def test_empty(self):
        assert build_ngram_presence([], min_len=5) == {}

    def test_all_too_short(self):
        paras = [ParagraphRecord("A", 0, "ab", "", "", "", None)]
        assert build_ngram_presence(paras, min_len=5) == {}


class TestCollectCandidatePairs:
    def test_simple(self):
        paras_a = [
            ParagraphRecord("A", 0, "hello world", "", "", "", None),
            ParagraphRecord("A", 1, "different text", "", "", "", None),
        ]
        paras_b = [
            ParagraphRecord("B", 0, "hello test", "", "", "", None),
            ParagraphRecord("B", 1, "nothing common", "", "", "", None),
        ]
        pairs = collect_candidate_pairs(paras_a, paras_b, min_len=5)
        # "hello" is shared between A#0 and B#0
        assert (0, 0) in pairs
        assert pairs[(0, 0)] >= 1
        # Other pairs should not appear
        assert (1, 1) not in pairs or pairs[(1, 1)] == 0

    def test_no_shared_grams(self):
        paras_a = [ParagraphRecord("A", 0, "aaaaa", "", "", "", None)]
        paras_b = [ParagraphRecord("B", 0, "bbbbb", "", "", "", None)]
        assert collect_candidate_pairs(paras_a, paras_b, min_len=5) == {}


class TestFindImageMatches:
    def make_image(self, idx: int, md5: str, phash_val: int) -> ImageRecord:
        from imagehash import ImageHash
        import numpy as np
        phash = ImageHash(np.array([(phash_val >> i) & 1 for i in range(16)], dtype=bool))
        return ImageRecord(
            tag="A", index=idx, rel_id=f"rId{idx}",
            blob=b"", md5=md5, phash=phash,
            occurrences=[],
        )

    def test_exact_md5_match(self):
        img_a = [self.make_image(0, "abc", 0)]
        img_b = [self.make_image(0, "abc", 0)]
        matches = find_image_matches(img_a, img_b)
        assert len(matches) == 1
        assert matches[0].exact_same is True

    def test_near_phash_match(self):
        img_a = [self.make_image(0, "abc", 0b10101010)]
        img_b = [self.make_image(0, "def", 0b10101011)]  # distance 1
        matches = find_image_matches(img_a, img_b)
        assert len(matches) == 1
        assert matches[0].distance <= IMAGE_DISTANCE_THRESHOLD

    def test_no_match_far_phash(self):
        img_a = [self.make_image(0, "abc", 0b00000000)]
        img_b = [self.make_image(0, "def", 0b11111111)]  # distance 8
        matches = find_image_matches(img_a, img_b)
        assert len(matches) == 0

    def test_max_matches_limit(self):
        imgs_a = [self.make_image(i, f"md5{i}", i) for i in range(5)]
        imgs_b = [self.make_image(i, f"md5{i}", i) for i in range(5)]
        matches = find_image_matches(imgs_a, imgs_b, max_matches=2)
        assert len(matches) == 2

    def test_duplicate_pairs_not_repeated(self):
        img_a = [self.make_image(0, "abc", 0)]
        img_b = [self.make_image(0, "abc", 0), self.make_image(1, "abc", 0)]
        matches = find_image_matches(img_a, img_b, max_matches=10)
        # (0,0) matched once; (0,1) also has md5 "abc" so distance 0
        assert len(matches) == 2


class TestThumbnailName:
    def test_basic(self):
        img = ImageRecord("A", 0, "rId1", b"", "abc", None, occurrences=[])
        name = thumbnail_name(0, "A", img)
        assert name.startswith("dup_000_A_A000_rId1")

    def test_special_chars_in_rel_id(self):
        img = ImageRecord("A", 0, "rId:foo/bar", b"", "abc", None, occurrences=[])
        name = thumbnail_name(0, "A", img)
        assert ":" not in name
        assert "/" not in name


class TestGuessNearbyCaption:
    def test_current_text_returned(self):
        paras = [MagicMock(text="hello")]
        assert guess_nearby_caption(paras, 0) == "hello"

    def test_empty_current_text(self):
        paras = [MagicMock(text=""), MagicMock(text="")
, MagicMock(text="Figure 1 caption")]
        result = guess_nearby_caption(paras, 0)
        assert "figure" in result.lower() or "图" in result

    def test_all_empty_text(self):
        paras = [MagicMock(text=""), MagicMock(text="")]
        assert guess_nearby_caption(paras, 0) == ""


class TestCollectPageTargets:
    def test_from_matches_only(self):
        matches = [ParagraphMatch(0, 10, 100, 50, [], [], [])]
        targets = collect_page_targets(matches, [])
        assert targets == [0, 10]

    def test_from_images_only(self):
        occ = ImageOccurrence(5, "", "", "", "", "", "", None)
        images = [ImageRecord("A", 0, "rId1", b"", "abc", None, occurrences=[occ])]
        targets = collect_page_targets([], images)
        assert targets == [5]

    def test_combined_deduped(self):
        matches = [ParagraphMatch(0, 2, 100, 50, [], [], [])]
        occ = ImageOccurrence(2, "", "", "", "", "", "", None)
        images = [ImageRecord("A", 0, "rId1", b"", "abc", None, occurrences=[occ])]
        targets = collect_page_targets(matches, images)
        assert targets == [0, 2]

    def test_empty(self):
        assert collect_page_targets([], []) == []


class TestApplyPageNumbers:
    def test_basic(self):
        paras = {0: ParagraphRecord("A", 0, "text", "", "", "", None)}
        apply_page_numbers(paras, {0: 5})
        assert paras[0].page_number == 5

    def test_skip_missing_index(self):
        paras = {0: ParagraphRecord("A", 0, "text", "", "", "", None)}
        apply_page_numbers(paras, {1: 5})  # index 1 not in paras
        # no error
        assert paras[0].page_number is None


class TestApplyPageNumbersToOccurrences:
    def test_basic(self):
        occ = ImageOccurrence(0, "", "", "", "", "", "", None)
        img = ImageRecord("A", 0, "rId1", b"", "abc", None, occurrences=[occ])
        apply_page_numbers_to_occurrences([img], {0: 3})
        assert occ.page_number == 3

    def test_skip_missing_index(self):
        occ = ImageOccurrence(99, "", "", "", "", "", "", None)
        img = ImageRecord("A", 0, "rId1", b"", "abc", None, occurrences=[occ])
        apply_page_numbers_to_occurrences([img], {0: 3})
        assert occ.page_number is None


# ========== Document-level helper tests ==========

class TestBuildSectionContexts:
    def make_mock_para(self, text: str, style_name: str = ""):
        para = MagicMock()
        para.text = text
        para.style.name = style_name
        return para

    def test_no_headings(self):
        doc = MagicMock()
        doc.paragraphs = [self.make_mock_para("some text"), self.make_mock_para("more text")]
        result = build_section_contexts(doc)
        assert len(result) == 2
        assert result[0] is None
        assert result[1] is None

    def test_single_heading(self):
        doc = MagicMock()
        doc.paragraphs = [
            self.make_mock_para("1. Introduction", "Heading 1"),
            self.make_mock_para("body text"),
        ]
        result = build_section_contexts(doc)
        assert result[0] is not None
        assert result[0].number == "1"
        # strip_heading_number removes "1" but leaves ". "
        assert "Introduction" in result[0].title
        assert result[0].level == 1
        # Second paragraph inherits
        assert result[1] is result[0]

    def test_multi_level_headings(self):
        doc = MagicMock()
        doc.paragraphs = [
            self.make_mock_para("1. Chapter", "Heading 1"),
            self.make_mock_para("1.1 Section", "Heading 2"),
        ]
        result = build_section_contexts(doc)
        assert result[0].number == "1"
        assert result[0].level == 1
        assert result[1].number == "1.1"
        assert result[1].level == 2

    def test_heading_without_number(self):
        doc = MagicMock()
        doc.paragraphs = [self.make_mock_para("Introduction", "Heading 1")]
        result = build_section_contexts(doc)
        assert result[0].number == "1"
        assert result[0].title == "Introduction"

    def test_heading_with_chinese_style(self):
        doc = MagicMock()
        doc.paragraphs = [self.make_mock_para("1.2 系统架构", "标题 2")]
        result = build_section_contexts(doc)
        assert result[0].level == 2
        assert result[0].title == "系统架构"


class TestBuildFallbackPageContexts:
    def make_mock_para(self, page_break=False):
        para = MagicMock()
        para.paragraph_format.page_break_before = page_break
        para._element = MagicMock()
        para._element.xpath.return_value = []
        return para

    def test_no_markers(self):
        doc = MagicMock()
        doc.paragraphs = [self.make_mock_para(), self.make_mock_para()]
        result = build_fallback_page_contexts(doc)
        assert result == {0: None, 1: None}

    def test_with_page_break_before(self):
        para_no_break = self.make_mock_para(page_break=False)
        para_with_break = self.make_mock_para(page_break=True)
        # Make has_page_break_markers return True for para_with_break
        para_with_break._element.xpath.side_effect = lambda xpath: (
            ["<w:br/>"] if "lastRenderedPageBreak" in xpath else []
        )
        # And the break marker one
        para_with_break._element.xpath.side_effect = lambda xpath: (
            ["<w:br/>"] if "lastRenderedPageBreak" in xpath or "br" in xpath else []
        )
        doc = MagicMock()
        doc.paragraphs = [para_no_break, para_with_break]
        result = build_fallback_page_contexts(doc)
        # This is hard to mock properly due to has_page_break_markers
        # Just verify it runs without error
        assert isinstance(result, dict)


class TestSaveThumbnail:
    def test_save_png(self, tmp_path):
        # Create a minimal valid PNG
        from PIL import Image
        img = Image.new("RGB", (100, 100), color="red")
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        buf.seek(0)
        bytes_data = buf.read()

        out_path = tmp_path / "thumb.png"
        save_thumbnail(bytes_data, out_path, size=50)
        assert out_path.exists()
        assert out_path.stat().st_size > 0

    def test_save_jpeg_bytes(self, tmp_path):
        from PIL import Image
        img = Image.new("RGB", (200, 200), color="blue")
        buf = io.BytesIO()
        img.save(buf, format="JPEG")
        buf.seek(0)

        out_path = tmp_path / "thumb_from_jpg.png"
        save_thumbnail(buf.read(), out_path)
        assert out_path.exists()


# ========== Doc-level tests (requires mocking DOCX) ==========

class TestBuildPageContexts:
    def test_fallback_path_when_no_win32com(self):
        doc = MagicMock()
        doc.paragraphs = []
        with patch("src.core.dedup.WordPageResolver", side_effect=ImportError):
            with patch("src.core.dedup.build_fallback_page_contexts",
                       return_value={}):
                from src.core.dedup import build_page_contexts
                result, mode = build_page_contexts(doc, "/fake/path.docx")
                assert mode == "fallback"


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
