import os
import tempfile
from pathlib import Path

import pytest

from cv_parser import extract_text, parse_candidate


def _write_rtf(tmp_path: Path, content: str) -> Path:
    rtf = "{\\rtf1\\ansi " + content.replace("\n", "\\par ") + "\\par }"
    path = tmp_path / "candidate.rtf"
    path.write_text(rtf, encoding="utf-8")
    return path


def test_extract_text_rtf():
    with tempfile.TemporaryDirectory() as tmp:
        path = _write_rtf(
            Path(tmp),
            "John Doe\nEmail: john@example.com\nPhone: +95 9 123 4567\nEducation: B.Sc. Computer Science\nExperience: 5 years\nSkills: Python, SQL",
        )
        text = extract_text(path)
        assert "John Doe" in text
        assert "john@example.com" in text
        assert "B.Sc. Computer Science" in text


def test_parse_candidate_rtf():
    with tempfile.TemporaryDirectory() as tmp:
        path = _write_rtf(
            Path(tmp),
            "John Doe\nEmail: john@example.com\nPhone: +95 9 123 4567\nEducation:\nB.Sc. Computer Science\nExperience:\n5 years as a developer\nSkills:\nPython, Django, SQL",
        )
        candidate = parse_candidate(path)
        assert candidate["name"] == "John Doe"
        assert candidate["email"] == "john@example.com"
        assert "Python" in candidate["skills"]
        assert candidate["raw_text"].strip() != ""


def test_extract_text_unsupported_format_raises():
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "candidate.txt"
        path.write_text("hello", encoding="utf-8")
        with pytest.raises(ValueError, match="Unsupported CV format"):
            extract_text(path)


def test_extract_text_empty_rtf():
    with tempfile.TemporaryDirectory() as tmp:
        path = _write_rtf(Path(tmp), "")
        text = extract_text(path)
        assert text.strip() == ""
