import tempfile
from pathlib import Path

import pytest

import import_local_cvs


def _write_rtf(path: Path, content: str) -> None:
    rtf = "{\\rtf1\\ansi " + content.replace("\n", "\\par ") + "\\par }"
    path.write_text(rtf, encoding="utf-8")


def test_supported_cv_files_includes_rtf():
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
        (root / "a.pdf").write_text("x", encoding="utf-8")
        (root / "b.docx").write_text("x", encoding="utf-8")
        (root / "c.rtf").write_text("x", encoding="utf-8")
        (root / "d.txt").write_text("x", encoding="utf-8")

        files = import_local_cvs.supported_cv_files(root)
        names = {p.name for p in files}
        assert names == {"a.pdf", "b.docx", "c.rtf"}


def test_import_local_cvs_parses_rtf_dry_run():
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
        _write_rtf(
            root / "candidate.rtf",
            "Alice Lwin\nEmail: alice@example.com\nPhone: +95 9 123 4567\nEducation: B.Sc. IT\nExperience: 3 years\nSkills: Python, Excel",
        )
        # Add an unsupported file to check the unsupported counter
        (root / "notes.txt").write_text("hello", encoding="utf-8")

        summary = import_local_cvs.import_local_cvs(root, dry_run=True)
        assert summary["parsed"] == 1
        assert summary["empty_text"] == 0
        assert summary["previewed"] == 1
        assert summary["unsupported"] == 1


def test_import_local_cvs_unsupported_only():
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
        (root / "image.jpg").write_bytes(b"\xff\xd8\xff")

        summary = import_local_cvs.import_local_cvs(root, dry_run=True)
        assert summary["parsed"] == 0
        assert summary["unsupported"] == 1
