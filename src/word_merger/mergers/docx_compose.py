from __future__ import annotations

from pathlib import Path

from docx import Document
from docxcompose.composer import Composer

from word_merger.mergers.base import MergeResult, ProgressCallback


_HEADER_LIMITATION_WARNING = (
    "docxcompose engine: per-source headers/footers may not be fully preserved "
    "(only the first document's section header carries through). For exact preservation "
    "use the Word COM engine on a Windows machine with Microsoft Word installed."
)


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
        try:
            master = Document(str(files[0]))
        except Exception as e:
            return MergeResult(
                success=False,
                output_path=output,
                error=f"failed to open {files[0].name}: {e}",
            )
        composer = Composer(master)
        if progress_cb:
            progress_cb(1, total)
        for i, f in enumerate(files[1:], start=2):
            try:
                self._add_blank_page(master)
                composer.append(Document(str(f)))
            except Exception as e:
                return MergeResult(
                    success=False,
                    output_path=output,
                    error=f"failed to merge {f.name}: {e}",
                )
            if progress_cb:
                progress_cb(i, total)
        try:
            master.save(str(output))
        except Exception as e:
            return MergeResult(
                success=False,
                output_path=output,
                error=f"failed to save output: {e}",
            )
        warnings = [_HEADER_LIMITATION_WARNING] if total > 1 else []
        return MergeResult(success=True, output_path=output, warnings=warnings)

    @staticmethod
    def _add_blank_page(doc) -> None:
        """Insert a fully blank page between the current content and what follows.

        A single page break only forces the next content onto a new page (a page
        boundary), it does NOT produce an empty page in between. To make a true
        blank page we need:
          1. a page break to end the current page,
          2. an empty paragraph that occupies the next page (rendered as just a
             paragraph mark — visually a blank page),
          3. a second page break to end the blank page so the following content
             starts on the page after.
        """
        from docx.enum.text import WD_BREAK
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        doc.add_paragraph()  # the blank page itself (paragraph mark only)
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
