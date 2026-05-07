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


def test_blank_page_break_count_equals_n_minus_one(sample_docs: list[Path], tmp_path: Path):
    files = sample_docs  # 3 files
    output = tmp_path / "merged.docx"

    DocxComposeMerger().merge(files, output)

    # Count <w:br w:type="page"/> elements introduced by the merger.
    # Each blank-page insertion adds exactly one page break in a paragraph the merger creates.
    import zipfile
    with zipfile.ZipFile(output) as z:
        body_xml = z.read("word/document.xml").decode("utf-8")
    page_breaks = body_xml.count('w:type="page"')
    # Some source docs may already contain page breaks; the merger must add exactly N-1 more.
    # Sample fixtures contain none, so count == N - 1 == 2.
    assert page_breaks == len(files) - 1
