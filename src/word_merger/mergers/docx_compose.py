from __future__ import annotations

from pathlib import Path

from docx import Document
from docxcompose.composer import Composer

from word_merger.mergers.base import MergeResult, ProgressCallback


class DocxComposeMerger:
    name = "docxcompose"

    def merge(
        self,
        files: list[Path],
        output: Path,
        progress_cb: ProgressCallback | None = None,
    ) -> MergeResult:
        if not files:
            return MergeResult(
                success=False, output_path=output, error="no input files"
            )
        total = len(files)
        master = Document(str(files[0]))
        composer = Composer(master)
        if progress_cb:
            progress_cb(1, total)
        for i, f in enumerate(files[1:], start=2):
            composer.append(Document(str(f)))
            if progress_cb:
                progress_cb(i, total)
        master.save(str(output))
        return MergeResult(success=True, output_path=output)
