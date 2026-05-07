from pathlib import Path

from docx import Document

from word_merger.mergers.docx_compose import DocxComposeMerger


def test_merge_two_docs_contains_both_bodies(sample_docs: list[Path], tmp_path: Path):
    files = sample_docs[:2]
    output = tmp_path / "merged.docx"

    result = DocxComposeMerger().merge(files, output)

    assert result.success is True
    assert output.exists()
    text = "\n".join(p.text for p in Document(output).paragraphs)
    assert "Introduction body content." in text
    assert "Main chapter body content." in text


def test_blank_page_pattern_between_documents(sample_docs: list[Path], tmp_path: Path):
    """Each separator inserts a true blank page = two page breaks bracketing
    one empty paragraph. With N source docs, that's 2*(N-1) page breaks plus
    N-1 empty paragraphs serving as the blank pages."""
    files = sample_docs  # 3 files
    output = tmp_path / "merged.docx"

    DocxComposeMerger().merge(files, output)

    import re
    import zipfile
    with zipfile.ZipFile(output) as z:
        body_xml = z.read("word/document.xml").decode("utf-8")

    page_breaks = body_xml.count('w:type="page"')
    expected_breaks = 2 * (len(files) - 1)
    assert page_breaks == expected_breaks, (
        f"expected {expected_breaks} page breaks (2 per separator), got {page_breaks}"
    )

    # Verify the structural pattern: page break -> empty paragraph -> page break
    # appears exactly N-1 times (once per separator).
    pattern = re.compile(
        r'<w:p[^>]*><w:r[^>]*><w:br w:type="page"/></w:r></w:p>'
        r'<w:p\s*/?>(?:</w:p>)?'  # empty paragraph (self-closing or empty content)
        r'<w:p[^>]*><w:r[^>]*><w:br w:type="page"/></w:r></w:p>'
    )
    matches = pattern.findall(body_xml)
    assert len(matches) == len(files) - 1, (
        f"expected {len(files) - 1} blank-page patterns, found {len(matches)}"
    )


def test_master_header_preserved_and_limitation_warned(sample_docs: list[Path], tmp_path: Path):
    """docxcompose preserves the first (master) doc's header but may drop others.

    The spec accepts this as a known limitation of the docxcompose engine; the
    Word COM engine handles full per-section header preservation. This test
    verifies (a) the master's header carries through and (b) the merger emits
    a clear warning so users know to fall back to Word COM for high-fidelity work.
    """
    output = tmp_path / "merged.docx"
    result = DocxComposeMerger().merge(sample_docs, output)

    merged = Document(output)
    all_header_text = " ".join(
        p.text
        for section in merged.sections
        for p in section.header.paragraphs
    )
    assert "INTRO HEADER" in all_header_text
    assert any("header" in w.lower() for w in result.warnings), (
        f"expected header-limitation warning, got: {result.warnings!r}"
    )


def test_corrupt_input_returns_failure_with_error_message(tmp_path: Path):
    bad = tmp_path / "broken.docx"
    bad.write_bytes(b"not a real zip")
    good = tmp_path / "good.docx"
    Document().save(good)
    output = tmp_path / "merged.docx"

    result = DocxComposeMerger().merge([good, bad], output)

    assert result.success is False
    assert result.error is not None
    assert "broken.docx" in result.error
