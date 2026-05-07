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
