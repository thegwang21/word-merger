from __future__ import annotations

from pathlib import Path

from word_merger.mergers.base import MergeResult, ProgressCallback


# Word constants (avoid runtime constant generation issues with EnsureDispatch)
WD_PAGE_BREAK = 7
WD_FORMAT_XML_DOCUMENT = 12
WD_ALERTS_NONE = 0
WD_STORY = 6  # for Selection.EndKey unit


class WordComMerger:
    name = "word"

    def merge(
        self,
        files: list[Path],
        output: Path,
        progress_cb: ProgressCallback | None = None,
    ) -> MergeResult:
        import win32com.client  # type: ignore[import-not-found]

        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = WD_ALERTS_NONE
        try:
            doc = word.Documents.Open(str(files[0].resolve()))
            if progress_cb:
                progress_cb(1, len(files))
            selection = word.Selection
            for i, f in enumerate(files[1:], start=2):
                selection.EndKey(Unit=WD_STORY)
                # True blank page = page break + empty paragraph + page break.
                # A single page break only creates a page boundary, not a blank
                # page in between.
                selection.InsertBreak(Type=WD_PAGE_BREAK)
                selection.TypeParagraph()
                selection.InsertBreak(Type=WD_PAGE_BREAK)
                selection.InsertFile(
                    FileName=str(f.resolve()),
                    ConfirmConversions=False,
                )
                if progress_cb:
                    progress_cb(i, len(files))
            doc.SaveAs2(str(output.resolve()), FileFormat=WD_FORMAT_XML_DOCUMENT)
            doc.Close(SaveChanges=False)
            return MergeResult(success=True, output_path=output)
        finally:
            word.Quit()
