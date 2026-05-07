from pathlib import Path

from docx import Document

from word_merger.pipeline import run


def test_empty_folder_returns_failure(tmp_path: Path):
    result = run(tmp_path, tmp_path / "out.docx", engine="docxcompose")
    assert result.success is False
    assert result.error and "no .docx" in result.error.lower()


def test_single_file_is_copied_as_output(tmp_path: Path):
    src = tmp_path / "only.docx"
    doc = Document()
    doc.add_paragraph("only doc")
    doc.save(src)
    output = tmp_path / "out.docx"

    result = run(tmp_path, output, engine="docxcompose")

    assert result.success is True
    assert output.exists()
    text = "\n".join(p.text for p in Document(output).paragraphs)
    assert "only doc" in text


def test_word_failure_falls_back_to_docxcompose(sample_docs: list[Path], tmp_path: Path, monkeypatch):
    output = tmp_path / "merged.docx"

    class ExplodingMerger:
        name = "word"

        def merge(self, files, out, progress_cb=None):
            raise RuntimeError("simulated COM crash")

    from word_merger import pipeline as pipeline_mod
    monkeypatch.setattr(pipeline_mod, "detect_word_available", lambda: True)
    monkeypatch.setattr(
        pipeline_mod,
        "_select_merger",
        lambda engine: ExplodingMerger() if engine in ("auto", "word") else pipeline_mod.DocxComposeMerger(),
    )

    result = pipeline_mod.run(tmp_path, output, engine="auto")

    assert result.success is True
    assert any("fallback" in w.lower() for w in result.warnings)
    assert output.exists()
