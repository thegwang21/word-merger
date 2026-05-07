from __future__ import annotations

import shutil
from pathlib import Path
from typing import Literal

from word_merger.mergers.base import MergeResult, ProgressCallback, detect_word_available
from word_merger.mergers.docx_compose import DocxComposeMerger
from word_merger.scanner import scan

Engine = Literal["auto", "word", "docxcompose"]


def _select_merger(engine: Engine):
    if engine == "docxcompose":
        return DocxComposeMerger()
    if engine == "word":
        from word_merger.mergers.word_com import WordComMerger
        return WordComMerger()
    if detect_word_available():
        from word_merger.mergers.word_com import WordComMerger
        return WordComMerger()
    return DocxComposeMerger()


def run(
    folder: Path,
    output: Path,
    engine: Engine = "auto",
    progress_cb: ProgressCallback | None = None,
) -> MergeResult:
    scan_result = scan(folder, output)
    if not scan_result.docx_files:
        return MergeResult(
            success=False,
            output_path=output,
            error="no .docx files found in folder",
        )
    if len(scan_result.docx_files) == 1:
        shutil.copyfile(scan_result.docx_files[0], output)
        return MergeResult(
            success=True,
            output_path=output,
            warnings=["only one input file; output is a copy with no blank page"],
        )
    merger = _select_merger(engine)
    try:
        result = merger.merge(scan_result.docx_files, output, progress_cb)
    except Exception as e:
        if engine in ("auto", "word") and merger.name != "docxcompose":
            fallback = DocxComposeMerger()
            result = fallback.merge(scan_result.docx_files, output, progress_cb)
            result.warnings.append(
                f"primary engine {merger.name!r} crashed ({e}); fallback to docxcompose succeeded"
                if result.success
                else f"primary engine {merger.name!r} crashed ({e}); fallback also failed"
            )
        else:
            result = MergeResult(
                success=False,
                output_path=output,
                error=f"{merger.name} crashed: {e}",
            )
    return result
