from pathlib import Path

import pytest
from docx import Document


def _make_doc(path: Path, header_text: str, body_text: str) -> None:
    doc = Document()
    section = doc.sections[0]
    section.header.paragraphs[0].text = header_text
    doc.add_paragraph(body_text)
    doc.save(path)


@pytest.fixture
def sample_docs(tmp_path: Path) -> list[Path]:
    """Three sample .docx files with distinct headers and bodies."""
    samples = [
        ("01_intro.docx",   "INTRO HEADER",   "Introduction body content."),
        ("02_main.docx",    "MAIN HEADER",    "Main chapter body content."),
        ("10_appendix.docx", "APPENDIX HEADER", "Appendix body content."),
    ]
    paths = []
    for name, header, body in samples:
        p = tmp_path / name
        _make_doc(p, header, body)
        paths.append(p)
    return paths


@pytest.fixture
def sample_folder(tmp_path: Path, sample_docs: list[Path]) -> Path:
    """tmp_path containing the three sample .docx files."""
    return tmp_path
