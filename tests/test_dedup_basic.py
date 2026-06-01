"""Basic tests for dedup module."""
import pytest
from pathlib import Path
from unittest.mock import MagicMock

from src.core.dedup import (
    normalize_text,
    extract_heading_level,
    strip_heading_number,
    merge_intervals,
    dedupe_strings,
    build_highlight_intervals,
    ParagraphRecord,
    ParagraphMatch,
)


def test_normalize_text():
    assert normalize_text("  hello   world  ") == "hello world"
    assert normalize_text("test\n\nnew") == "test new"
    assert normalize_text("") == ""


def test_extract_heading_level():
    assert extract_heading_level("Heading 1") == 1
    assert extract_heading_level("heading 2") == 2
    assert extract_heading_level("标题 3") == 3
    assert extract_heading_level("Normal") is None
    assert extract_heading_level("") is None


def test_strip_heading_number():
    assert strip_heading_number("1.2.3 Title") == "Title"
    assert strip_heading_number("1 Introduction") == "Introduction"
    assert strip_heading_number("No number") == "No number"


def test_merge_intervals():
    assert merge_intervals([(1, 3), (2, 5), (7, 9)]) == [(1, 5), (7, 9)]
    assert merge_intervals([]) == []
    assert merge_intervals([(1, 2)]) == [(1, 2)]


def test_dedupe_strings():
    result = dedupe_strings(["abc", "def", "abc", "ghi"])
    assert "abc" in result
    assert "def" in result
    assert "ghi" in result
    assert len(result) == 3


def test_dedupe_strings_limit():
    chunks = [f"chunk{i}" for i in range(10)]
    result = dedupe_strings(chunks, limit=3)
    assert len(result) == 3


if __name__ == "__main__":
    pytest.main([__file__, "-v"])
